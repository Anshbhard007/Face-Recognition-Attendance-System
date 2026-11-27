"""
Face Recognition Attendance Management System
=============================================
A desktop application built with Tkinter, OpenCV (YuNet + SFace), and SQLite.

Run with:  python app.py

Code layout (top to bottom):
  1. Configuration, themes and small utilities
  2. Database           - SQLite schema, migrations and all queries
  3. ModelManager / FaceEngine / CameraThread - face detection + recognition
  4. AttendanceService  - check-in / check-out rules
  5. ScheduleService / ReportService - schedules, monthly reports, analytics, PDF/Excel
  6. CredentialStore / NotificationService - SMTP email + Twilio WhatsApp
  7. GUI widgets, then one class per page, then the App window
"""
import calendar
import hashlib
import hmac
import os
import queue
import re
import secrets
import shutil
import smtplib
import sqlite3
import ssl
import threading
import time
import traceback
import urllib.request
from collections import deque
from datetime import date, datetime, timedelta
from email.message import EmailMessage
from pathlib import Path

import numpy as np
import pandas as pd

import tkinter as tk
from tkinter import ttk, messagebox, filedialog, simpledialog

# Heavy / optional libraries are imported defensively so the app can still
# start (and explain what is missing) if one of them is not installed.
try:
    import cv2
except ImportError:  # pragma: no cover
    cv2 = None
try:
    from PIL import Image, ImageTk
except ImportError:  # pragma: no cover
    Image = ImageTk = None
try:
    from matplotlib.figure import Figure
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
except ImportError:  # pragma: no cover
    Figure = FigureCanvasTkAgg = None
try:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
except ImportError:  # pragma: no cover
    openpyxl = None
try:
    from reportlab.lib import colors as rl_colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import mm
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, TableStyle
    from reportlab.platypus import Table as RLTable   # (the GUI also defines its own Table class)
except ImportError:  # pragma: no cover
    rl_colors = None
try:
    import keyring  # optional: secure OS credential storage
except Exception:  # pragma: no cover
    keyring = None

# ----------------------------------------------------------------------------
# 1. CONFIGURATION
# ----------------------------------------------------------------------------
APP_NAME = "FaceAttend Pro"
BASE_DIR = Path(__file__).resolve().parent
MODEL_DIR = BASE_DIR / "models"
DB_DIR = BASE_DIR / "database"
EXPORT_DIR = BASE_DIR / "exports"
DB_PATH = DB_DIR / "attendance.db"
for _d in (MODEL_DIR, DB_DIR, EXPORT_DIR):
    _d.mkdir(exist_ok=True)

# Official OpenCV Model Zoo files. They are stored with Git-LFS, so the
# "media" URL is the one that serves the real binary.
MODELS = {
    "yunet": {
        "file": "face_detection_yunet_2023mar.onnx",
        "urls": [
            "https://media.githubusercontent.com/media/opencv/opencv_zoo/main/models/face_detection_yunet/face_detection_yunet_2023mar.onnx",
            "https://github.com/opencv/opencv_zoo/raw/main/models/face_detection_yunet/face_detection_yunet_2023mar.onnx",
        ],
        "min_bytes": 150_000,
    },
    "sface": {
        "file": "face_recognition_sface_2021dec.onnx",
        "urls": [
            "https://media.githubusercontent.com/media/opencv/opencv_zoo/main/models/face_recognition_sface/face_recognition_sface_2021dec.onnx",
            "https://github.com/opencv/opencv_zoo/raw/main/models/face_recognition_sface/face_recognition_sface_2021dec.onnx",
        ],
        "min_bytes": 30_000_000,
    },
}

DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
ROLES = ["Student", "Teacher", "Staff", "Employee", "Other"]
RESOLUTIONS = ["640x480", "800x600", "1280x720", "1920x1080"]
ALERT_TYPES = ["Unknown face", "Camera error", "Duplicate attendance", "Failed recognition",
               "Database error", "Model error", "Notification error"]
SOURCES = ["Auto", "Manual confirm", "Manual entry"]
THEME_LABELS = {"dark": "Dark Navy + Teal", "light": "Light Gray + Blue"}

THEMES = {
    "dark": dict(bg="#0F172A", sidebar="#111827", card="#1E293B", accent="#14B8A6", accent2="#38BDF8",
                 success="#22C55E", warning="#F59E0B", error="#EF4444", text="#F8FAFC", muted="#94A3B8",
                 border="#334155", input="#0F172A", hover="#273449", on_accent="#0F172A", select="#134E4A"),
    "light": dict(bg="#F8FAFC", sidebar="#FFFFFF", card="#FFFFFF", accent="#2563EB", accent2="#0EA5E9",
                  success="#16A34A", warning="#D97706", error="#DC2626", text="#0F172A", muted="#64748B",
                  border="#E2E8F0", input="#F1F5F9", hover="#EEF2F7", on_accent="#FFFFFF", select="#DBEAFE"),
}

DEFAULT_SETTINGS = {
    "theme": "dark", "threshold": "0.363", "camera_index": "0", "camera_res": "640x480",
    "default_class": "", "default_session": "", "default_location": "",
    "attendance_mode": "auto",            # auto | manual
    "late_grace": "10",                   # minutes after scheduled start
    "att_threshold": "75",                # % below which a person is flagged
    "org_name": "My Institute", "report_footer": "Generated by FaceAttend Pro",
    "report_signature": "1", "count_nodata_absent": "0",
    "min_face": "70", "motion_check": "0", "cooldown_sec": "10", "stable_frames": "3",
    "checkout_min_minutes": "1", "default_cc": "",
    "admin_pin": "",
}
DEFAULT_NS = {   # notification settings (NON-secret values only)
    "smtp_host": "", "smtp_port": "587", "smtp_user": "", "smtp_security": "STARTTLS",
    "email_recipient": "", "twilio_sid": "", "twilio_from": "", "whatsapp_recipient": "",
    "summary_enabled": "0", "summary_time": "17:00", "summary_channel": "Email",
    "summary_recipient": "", "summary_scope": "All", "summary_auto": "0",
    "parent_channel": "Email",
}


# ----------------------------------------------------------------------------
# Small utilities
# ----------------------------------------------------------------------------
def now_str():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def parse_dt(s):
    try:
        return datetime.strptime(s, "%Y-%m-%d %H:%M:%S") if s else None
    except (ValueError, TypeError):
        return None


def parse_date(s):
    try:
        return datetime.strptime(s.strip(), "%Y-%m-%d").date()
    except (ValueError, AttributeError):
        return None


def parse_hm(s):
    """'09:30' -> 'HH:MM' normalised string or None."""
    try:
        return datetime.strptime(s.strip(), "%H:%M").strftime("%H:%M")
    except (ValueError, AttributeError):
        return None


def hm_to_min(s):
    h, m = s.split(":")
    return int(h) * 60 + int(m)


def fmt_duration(seconds):
    if seconds is None:
        return "Not available"
    seconds = int(seconds)
    return f"{seconds // 3600}h {seconds % 3600 // 60:02d}m"


def safe_float(v, default):
    try:
        return float(v)
    except (TypeError, ValueError):
        return default


def safe_int(v, default):
    try:
        return int(v)
    except (TypeError, ValueError):
        return default


EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
ID_RE = re.compile(r"^[A-Za-z0-9_\-]{1,30}$")


def normalise_phone(raw, default_cc=""):
    """Return an E.164 number like +919876543210, or None when invalid."""
    if not raw:
        return None
    s = re.sub(r"[\s\-().]", "", str(raw))
    if s.startswith("whatsapp:"):
        s = s[9:]
    if s.startswith("00"):
        s = "+" + s[2:]
    if not s.startswith("+") and default_cc:
        s = default_cc.strip() + s.lstrip("0")
    return s if re.fullmatch(r"\+[1-9]\d{7,14}", s) else None


def hash_pin(pin, salt=None):
    salt = salt or secrets.token_hex(8)
    h = hashlib.pbkdf2_hmac("sha256", pin.encode(), salt.encode(), 100_000).hex()
    return f"{salt}${h}"


def check_pin(pin, stored):
    try:
        salt, _ = stored.split("$")
        return hmac.compare_digest(hash_pin(pin, salt), stored)
    except ValueError:
        return False


def log_exc(where):
    print(f"[{where}] " + traceback.format_exc())


# ----------------------------------------------------------------------------
# 2. DATABASE
# ----------------------------------------------------------------------------
SCHEMA_V1 = """
CREATE TABLE IF NOT EXISTS people(
    person_id TEXT PRIMARY KEY, name TEXT NOT NULL, role TEXT DEFAULT 'Student',
    department TEXT DEFAULT '', email TEXT DEFAULT '', phone TEXT DEFAULT '',
    created_at TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS face_embeddings(
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    person_id TEXT NOT NULL REFERENCES people(person_id) ON DELETE CASCADE,
    embedding BLOB NOT NULL, quality REAL DEFAULT 0, created_at TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS guardians(
    person_id TEXT PRIMARY KEY REFERENCES people(person_id) ON DELETE CASCADE,
    name TEXT DEFAULT '', phone TEXT DEFAULT '', email TEXT DEFAULT '');
CREATE TABLE IF NOT EXISTS classes(
    id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL, code TEXT NOT NULL UNIQUE,
    subject TEXT DEFAULT '', teacher TEXT DEFAULT '', department TEXT DEFAULT '',
    room TEXT DEFAULT '', duration_min INTEGER DEFAULT 60);
CREATE TABLE IF NOT EXISTS class_enrollment(
    class_id INTEGER NOT NULL REFERENCES classes(id) ON DELETE CASCADE,
    person_id TEXT NOT NULL REFERENCES people(person_id) ON DELETE CASCADE,
    PRIMARY KEY(class_id, person_id));
CREATE TABLE IF NOT EXISTS sessions(
    id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL UNIQUE, is_default INTEGER DEFAULT 0);
CREATE TABLE IF NOT EXISTS locations(
    id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL UNIQUE, is_default INTEGER DEFAULT 0);
CREATE TABLE IF NOT EXISTS timetable(
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    class_id INTEGER NOT NULL REFERENCES classes(id) ON DELETE CASCADE,
    day_of_week INTEGER NOT NULL CHECK(day_of_week BETWEEN 0 AND 6),
    start_time TEXT NOT NULL, end_time TEXT NOT NULL, room TEXT DEFAULT '', teacher TEXT DEFAULT '',
    session_id INTEGER REFERENCES sessions(id) ON DELETE SET NULL,
    location_id INTEGER REFERENCES locations(id) ON DELETE SET NULL);
-- Attendance rows keep their own copies of names/ids so history survives deletions.
CREATE TABLE IF NOT EXISTS attendance_records(
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    person_id TEXT NOT NULL, person_name TEXT NOT NULL,
    class_id INTEGER NOT NULL DEFAULT 0, class_name TEXT DEFAULT '',
    session_id INTEGER NOT NULL DEFAULT 0, session_name TEXT DEFAULT '',
    slot_id INTEGER NOT NULL DEFAULT 0, location_name TEXT DEFAULT '',
    att_date TEXT NOT NULL, check_in TEXT NOT NULL, check_out TEXT,
    status TEXT NOT NULL DEFAULT 'Present' CHECK(status IN ('Present','Late')),
    similarity REAL, source TEXT DEFAULT 'Auto', checkout_source TEXT, scheduled_start TEXT,
    UNIQUE(person_id, att_date, class_id, session_id, slot_id));
CREATE TABLE IF NOT EXISTS attendance_events(
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    record_id INTEGER NOT NULL REFERENCES attendance_records(id) ON DELETE CASCADE,
    event_type TEXT NOT NULL CHECK(event_type IN ('check_in','check_out')),
    ts TEXT NOT NULL, similarity REAL, source TEXT);
CREATE TABLE IF NOT EXISTS settings(key TEXT PRIMARY KEY, value TEXT);
CREATE TABLE IF NOT EXISTS notification_settings(key TEXT PRIMARY KEY, value TEXT);
CREATE TABLE IF NOT EXISTS alerts(
    id INTEGER PRIMARY KEY AUTOINCREMENT, ts TEXT NOT NULL, type TEXT NOT NULL,
    message TEXT NOT NULL, details TEXT DEFAULT '');
CREATE TABLE IF NOT EXISTS notification_logs(
    id INTEGER PRIMARY KEY AUTOINCREMENT, ts TEXT NOT NULL, channel TEXT NOT NULL,
    recipient TEXT, subject TEXT, event_key TEXT, status TEXT NOT NULL,
    provider_id TEXT, error TEXT);
CREATE INDEX IF NOT EXISTS ix_att_date ON attendance_records(att_date);
CREATE INDEX IF NOT EXISTS ix_att_person ON attendance_records(person_id, att_date);
CREATE INDEX IF NOT EXISTS ix_att_class ON attendance_records(class_id, att_date);
CREATE INDEX IF NOT EXISTS ix_emb_person ON face_embeddings(person_id);
CREATE INDEX IF NOT EXISTS ix_tt_day ON timetable(day_of_week, start_time);
CREATE INDEX IF NOT EXISTS ix_people_name ON people(name);
CREATE INDEX IF NOT EXISTS ix_alert_ts ON alerts(ts);
CREATE INDEX IF NOT EXISTS ix_notif_key ON notification_logs(event_key);
"""
REQUIRED_TABLES = {"people", "face_embeddings", "attendance_records", "classes", "timetable",
                   "sessions", "locations", "settings", "alerts", "notification_logs"}


class Database:
    """Thread-safe wrapper around one SQLite connection (guarded by an RLock)."""

    def __init__(self, path=DB_PATH):
        self.path = Path(path)
        self.lock = threading.RLock()
        self._open()
        self.migrate()

    def _open(self):
        self.conn = sqlite3.connect(str(self.path), check_same_thread=False)
        self.conn.row_factory = sqlite3.Row
        self.conn.execute("PRAGMA foreign_keys=ON")
        self.conn.execute("PRAGMA journal_mode=WAL")

    def close(self):
        with self.lock:
            try:
                self.conn.close()
            except sqlite3.Error:
                pass

    # -- migrations ------------------------------------------------------------
    def migrate(self):
        """Safe, additive migrations driven by PRAGMA user_version."""
        with self.lock:
            ver = self.conn.execute("PRAGMA user_version").fetchone()[0]
            migrations = [self._m1]          # append _m2, _m3 ... for future schema changes
            for i, fn in enumerate(migrations, start=1):
                if ver < i:
                    fn()
                    self.conn.execute(f"PRAGMA user_version={i}")
                    self.conn.commit()
            # Seed defaults only when a key is missing (never overwrite user values).
            for k, v in DEFAULT_SETTINGS.items():
                self.conn.execute("INSERT OR IGNORE INTO settings(key,value) VALUES(?,?)", (k, v))
            for k, v in DEFAULT_NS.items():
                self.conn.execute("INSERT OR IGNORE INTO notification_settings(key,value) VALUES(?,?)", (k, v))
            self.conn.commit()

    def _m1(self):
        self.conn.executescript(SCHEMA_V1)

    # -- low level helpers -------------------------------------------------------
    def q(self, sql, params=()):
        with self.lock:
            return self.conn.execute(sql, params).fetchall()

    def q1(self, sql, params=()):
        rows = self.q(sql, params)
        return rows[0] if rows else None

    def scalar(self, sql, params=(), default=0):
        r = self.q1(sql, params)
        return r[0] if r and r[0] is not None else default

    def x(self, sql, params=()):
        with self.lock:
            try:
                cur = self.conn.execute(sql, params)
                self.conn.commit()
                return cur.lastrowid
            except sqlite3.Error:
                self.conn.rollback()
                raise

    def df(self, sql, params=()):
        with self.lock:
            return pd.read_sql_query(sql, self.conn, params=params)

    def transaction(self, statements):
        """statements: list of (sql, params). All succeed or none do."""
        with self.lock:
            try:
                for sql, params in statements:
                    self.conn.execute(sql, params)
                self.conn.commit()
            except sqlite3.Error:
                self.conn.rollback()
                raise

    def status(self):
        try:
            ok = self.scalar("PRAGMA quick_check", default="?") == "ok"
            size = self.path.stat().st_size / 1024
            return ok, f"{self.path.name} - {size:.0f} KB"
        except Exception as e:  # noqa
            return False, str(e)

    # -- settings ----------------------------------------------------------------
    def get(self, key, default=None):
        r = self.q1("SELECT value FROM settings WHERE key=?", (key,))
        return r[0] if r else DEFAULT_SETTINGS.get(key, default)

    def set(self, key, value):
        self.x("INSERT INTO settings(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
               (key, str(value)))

    def get_ns(self, key):
        r = self.q1("SELECT value FROM notification_settings WHERE key=?", (key,))
        return r[0] if r else DEFAULT_NS.get(key, "")

    def set_ns(self, key, value):
        self.x("INSERT INTO notification_settings(key,value) VALUES(?,?) "
               "ON CONFLICT(key) DO UPDATE SET value=excluded.value", (key, str(value)))

    # -- alerts ------------------------------------------------------------------
    def alert(self, type_, message, details=""):
        try:
            self.x("INSERT INTO alerts(ts,type,message,details) VALUES(?,?,?,?)",
                   (now_str(), type_, message, details))
        except sqlite3.Error:
            log_exc("alert")

    # -- people ------------------------------------------------------------------
    def person_exists(self, pid):
        return self.q1("SELECT 1 FROM people WHERE person_id=?", (pid,)) is not None

    def add_person(self, p, embeddings, class_id=None):
        """Insert person, guardian, class link and embeddings in ONE transaction."""
        ts = now_str()
        st = [("INSERT INTO people(person_id,name,role,department,email,phone,created_at) VALUES(?,?,?,?,?,?,?)",
               (p["person_id"], p["name"], p["role"], p["department"], p["email"], p["phone"], ts)),
              ("INSERT INTO guardians(person_id,name,phone,email) VALUES(?,?,?,?)",
               (p["person_id"], p["g_name"], p["g_phone"], p["g_email"]))]
        for emb, qual in embeddings:
            st.append(("INSERT INTO face_embeddings(person_id,embedding,quality,created_at) VALUES(?,?,?,?)",
                       (p["person_id"], np.asarray(emb, np.float32).tobytes(), float(qual), ts)))
        if class_id:
            st.append(("INSERT OR IGNORE INTO class_enrollment(class_id,person_id) VALUES(?,?)",
                       (class_id, p["person_id"])))
        self.transaction(st)

    def update_person(self, p):
        self.transaction([
            ("UPDATE people SET name=?,role=?,department=?,email=?,phone=? WHERE person_id=?",
             (p["name"], p["role"], p["department"], p["email"], p["phone"], p["person_id"])),
            ("INSERT INTO guardians(person_id,name,phone,email) VALUES(?,?,?,?) ON CONFLICT(person_id) "
             "DO UPDATE SET name=excluded.name,phone=excluded.phone,email=excluded.email",
             (p["person_id"], p["g_name"], p["g_phone"], p["g_email"]))])

    def delete_person(self, pid):
        """Attendance history is NOT touched: those rows hold their own copy of id + name."""
        self.x("DELETE FROM people WHERE person_id=?", (pid,))   # cascades to embeddings/guardian/enrollment

    def get_person(self, pid):
        return self.q1("""SELECT p.*, g.name g_name, g.phone g_phone, g.email g_email,
                          (SELECT COUNT(*) FROM face_embeddings e WHERE e.person_id=p.person_id) samples
                          FROM people p LEFT JOIN guardians g ON g.person_id=p.person_id
                          WHERE p.person_id=?""", (pid,))

    def list_people(self, search="", role="", dept="", class_id=None):
        sql = """SELECT p.person_id, p.name, p.role, p.department, p.email, p.phone,
                 (SELECT COUNT(*) FROM face_embeddings e WHERE e.person_id=p.person_id) samples,
                 (SELECT GROUP_CONCAT(c.code, ', ') FROM class_enrollment ce
                    JOIN classes c ON c.id=ce.class_id WHERE ce.person_id=p.person_id) classes
                 FROM people p WHERE 1=1"""
        pr = []
        if search:
            sql += " AND (p.person_id LIKE ? OR p.name LIKE ?)"
            pr += [f"%{search}%"] * 2
        if role:
            sql += " AND p.role=?"; pr.append(role)
        if dept:
            sql += " AND p.department=?"; pr.append(dept)
        if class_id:
            sql += " AND p.person_id IN (SELECT person_id FROM class_enrollment WHERE class_id=?)"; pr.append(class_id)
        return self.q(sql + " ORDER BY p.name", pr)

    def departments(self):
        rows = self.q("SELECT department d FROM people UNION SELECT department FROM classes")
        return sorted({r[0] for r in rows if r[0]})

    def load_gallery(self):
        """-> {person_id: (name, [embedding,...])}"""
        out = {}
        for r in self.q("""SELECT e.person_id, p.name, e.embedding FROM face_embeddings e
                           JOIN people p ON p.person_id=e.person_id"""):
            emb = np.frombuffer(r["embedding"], np.float32).copy()
            out.setdefault(r["person_id"], (r["name"], []))[1].append(emb)
        return out

    # -- classes / enrollment ----------------------------------------------------------
    def list_classes(self, search=""):
        sql = """SELECT c.*, (SELECT COUNT(*) FROM class_enrollment e WHERE e.class_id=c.id) students
                 FROM classes c WHERE 1=1"""
        pr = []
        if search:
            sql += " AND (c.name LIKE ? OR c.code LIKE ? OR c.subject LIKE ? OR c.teacher LIKE ?)"
            pr = [f"%{search}%"] * 4
        return self.q(sql + " ORDER BY c.name", pr)

    def get_class(self, cid):
        return self.q1("SELECT * FROM classes WHERE id=?", (cid,)) if cid else None

    def save_class(self, d, cid=None):
        vals = (d["name"], d["code"], d["subject"], d["teacher"], d["department"], d["room"], d["duration_min"])
        if cid:
            self.x("UPDATE classes SET name=?,code=?,subject=?,teacher=?,department=?,room=?,duration_min=? "
                   "WHERE id=?", vals + (cid,))
            return cid
        return self.x("INSERT INTO classes(name,code,subject,teacher,department,room,duration_min) "
                      "VALUES(?,?,?,?,?,?,?)", vals)

    def delete_class(self, cid):
        self.x("DELETE FROM classes WHERE id=?", (cid,))   # timetable + enrollment cascade; history kept

    def class_students(self, cid):
        return self.q("""SELECT p.person_id, p.name FROM class_enrollment e JOIN people p
                         ON p.person_id=e.person_id WHERE e.class_id=? ORDER BY p.name""", (cid,))

    def enroll(self, cid, pid):
        self.x("INSERT OR IGNORE INTO class_enrollment(class_id,person_id) VALUES(?,?)", (cid, pid))

    def unenroll(self, cid, pid):
        self.x("DELETE FROM class_enrollment WHERE class_id=? AND person_id=?", (cid, pid))

    # -- sessions / locations -------------------------------------------------------------
    def list_named(self, table):
        assert table in ("sessions", "locations")
        return self.q(f"SELECT * FROM {table} ORDER BY name")

    def add_named(self, table, name):
        assert table in ("sessions", "locations")
        return self.x(f"INSERT INTO {table}(name) VALUES(?)", (name,))

    def rename_named(self, table, id_, name):
        assert table in ("sessions", "locations")
        self.x(f"UPDATE {table} SET name=? WHERE id=?", (name, id_))

    def delete_named(self, table, id_):
        assert table in ("sessions", "locations")
        self.x(f"DELETE FROM {table} WHERE id=?", (id_,))

    def set_default_named(self, table, id_):
        assert table in ("sessions", "locations")
        self.transaction([(f"UPDATE {table} SET is_default=0", ()),
                          (f"UPDATE {table} SET is_default=1 WHERE id=?", (id_,))])
        self.set("default_session" if table == "sessions" else "default_location", id_)

    def name_of(self, table, id_):
        r = self.q1(f"SELECT name FROM {table} WHERE id=?", (id_,)) if id_ else None
        return r[0] if r else ""

    # -- timetable ---------------------------------------------------------------------------
    TT_SQL = """SELECT t.*, c.name class_name, c.code class_code, c.subject,
                COALESCE(NULLIF(t.teacher,''), c.teacher) teacher_eff,
                COALESCE(NULLIF(t.room,''), c.room) room_eff,
                s.name session_name, l.name location_name
                FROM timetable t JOIN classes c ON c.id=t.class_id
                LEFT JOIN sessions s ON s.id=t.session_id LEFT JOIN locations l ON l.id=t.location_id"""

    def timetable(self, day=None):
        if day is None:
            return self.q(self.TT_SQL + " ORDER BY t.day_of_week, t.start_time")
        return self.q(self.TT_SQL + " WHERE t.day_of_week=? ORDER BY t.start_time", (day,))

    def timetable_entry(self, tid):
        return self.q1(self.TT_SQL + " WHERE t.id=?", (tid,)) if tid else None

    def tt_conflicts(self, d, ignore_id=None):
        """Return human-readable conflicts (same class, room or teacher overlapping on that day)."""
        out = []
        for r in self.timetable(d["day_of_week"]):
            if ignore_id and r["id"] == ignore_id:
                continue
            overlap = d["start_time"] < r["end_time"] and r["start_time"] < d["end_time"]
            if not overlap:
                continue
            what = f'{r["class_name"]} {r["start_time"]}-{r["end_time"]}'
            if r["class_id"] == d["class_id"]:
                out.append(f"Same class already scheduled: {what}")
            if d["room"] and r["room_eff"] and d["room"].lower() == r["room_eff"].lower():
                out.append(f"Room {d['room']} is busy: {what}")
            if d["teacher"] and r["teacher_eff"] and d["teacher"].lower() == r["teacher_eff"].lower():
                out.append(f"Teacher {d['teacher']} is busy: {what}")
        return out

    def save_tt(self, d, tid=None):
        vals = (d["class_id"], d["day_of_week"], d["start_time"], d["end_time"], d["room"], d["teacher"],
                d["session_id"], d["location_id"])
        if tid:
            self.x("UPDATE timetable SET class_id=?,day_of_week=?,start_time=?,end_time=?,room=?,teacher=?,"
                   "session_id=?,location_id=? WHERE id=?", vals + (tid,))
            return tid
        return self.x("INSERT INTO timetable(class_id,day_of_week,start_time,end_time,room,teacher,session_id,"
                      "location_id) VALUES(?,?,?,?,?,?,?,?)", vals)

    def delete_tt(self, tid):
        self.x("DELETE FROM timetable WHERE id=?", (tid,))

    # -- backup / restore ----------------------------------------------------------------------
    def backup_to(self, dest):
        with self.lock:
            dst = sqlite3.connect(str(dest))
            try:
                self.conn.backup(dst)
            finally:
                dst.close()

    @staticmethod
    def validate_backup(path):
        """Return (ok, message). Never touches the live database."""
        try:
            con = sqlite3.connect(f"file:{path}?mode=ro", uri=True)
            try:
                if con.execute("PRAGMA integrity_check").fetchone()[0] != "ok":
                    return False, "The file failed SQLite's integrity check."
                tables = {r[0] for r in con.execute("SELECT name FROM sqlite_master WHERE type='table'")}
                missing = REQUIRED_TABLES - tables
                if missing:
                    return False, "Not an attendance backup. Missing tables: " + ", ".join(sorted(missing))
                n = con.execute("SELECT COUNT(*) FROM people").fetchone()[0]
                a = con.execute("SELECT COUNT(*) FROM attendance_records").fetchone()[0]
                return True, f"Valid backup: {n} people, {a} attendance records."
            finally:
                con.close()
        except sqlite3.Error as e:
            return False, f"Cannot open file as a database: {e}"

    def restore_from(self, src):
        """Copy a validated backup INTO the live connection, keeping a safety copy first."""
        safety = DB_DIR / f"pre_restore_{datetime.now():%Y%m%d_%H%M%S}.db"
        self.backup_to(safety)
        with self.lock:
            s = sqlite3.connect(str(src))
            try:
                s.backup(self.conn)
            finally:
                s.close()
            self.conn.execute("PRAGMA foreign_keys=ON")
        self.migrate()     # bring an older backup up to the current schema
        return safety


# ----------------------------------------------------------------------------
# 3. FACE RECOGNITION  (YuNet detection + SFace embeddings)
# ----------------------------------------------------------------------------
class ModelManager:
    """Checks for the two ONNX files and downloads whichever is missing."""

    @staticmethod
    def path(key):
        return MODEL_DIR / MODELS[key]["file"]

    @classmethod
    def is_valid(cls, key):
        p = cls.path(key)
        return p.exists() and p.stat().st_size >= MODELS[key]["min_bytes"]

    @classmethod
    def missing(cls):
        return [k for k in MODELS if not cls.is_valid(k)]

    @classmethod
    def ensure(cls, progress=None):
        """Download missing models. Returns (ok, message). Safe to call from a worker thread."""
        errors = []
        for key in cls.missing():
            info, dest = MODELS[key], cls.path(key)
            done = False
            for url in info["urls"]:
                tmp = dest.with_suffix(".part")
                try:
                    if progress:
                        progress(f"Downloading {info['file']} ...")
                    req = urllib.request.Request(url, headers={"User-Agent": "FaceAttend/1.0"})
                    with urllib.request.urlopen(req, timeout=60) as r, open(tmp, "wb") as f:
                        shutil.copyfileobj(r, f)
                    if tmp.stat().st_size < info["min_bytes"]:   # e.g. a Git-LFS pointer file
                        raise IOError(f"downloaded file too small ({tmp.stat().st_size} bytes)")
                    tmp.replace(dest)
                    done = True
                    break
                except Exception as e:  # noqa
                    errors.append(f"{info['file']}: {e}")
                    try:
                        tmp.unlink()
                    except OSError:
                        pass
            if not done:
                pass
        still = cls.missing()
        if still:
            names = ", ".join(MODELS[k]["file"] for k in still)
            return False, (f"Could not download: {names}. Download them manually from the OpenCV Model Zoo "
                           f"and place them in '{MODEL_DIR}'. Details: " + " | ".join(errors[-2:]))
        return True, "Models ready."


class MotionTracker:
    """Very small heuristic: does the pixel content inside a face box change over time?
    This only detects *movement*. A video replayed on a phone also moves, so this is NOT
    secure liveness / anti-spoofing."""

    def __init__(self):
        self.prev = None
        self.tracks = []        # [cx, cy, deque_of_motion_values, last_seen_frame]
        self.frame_no = 0

    def update(self, frame, boxes):
        self.frame_no += 1
        gray = cv2.cvtColor(frame, cv2.COLOR_BGR2GRAY)
        out = []
        for (x, y, w, h) in boxes:
            x, y = max(0, int(x)), max(0, int(y))
            crop = gray[y:y + int(h), x:x + int(w)]
            if crop.size == 0:
                out.append(False)
                continue
            crop = cv2.resize(crop, (48, 48)).astype(np.float32)
            cx, cy = x + w / 2, y + h / 2
            tr = next((t for t in self.tracks if abs(t[0] - cx) < w * .6 and abs(t[1] - cy) < h * .6), None)
            if tr is None:
                tr = [cx, cy, deque(maxlen=12), self.frame_no, crop]
                self.tracks.append(tr)
                out.append(False)
                continue
            motion = float(np.abs(crop - tr[4]).mean())
            tr[0], tr[1], tr[3], tr[4] = cx, cy, self.frame_no, crop
            tr[2].append(motion)
            out.append(len(tr[2]) >= 4 and max(tr[2]) > 3.0)
        self.tracks = [t for t in self.tracks if self.frame_no - t[3] < 30]
        return out


class FaceEngine:
    """Wraps YuNet (detector) + SFace (recognizer) and the in-memory gallery of known faces."""

    def __init__(self, db):
        self.db = db
        self.lock = threading.Lock()      # OpenCV DNN objects are used from several threads
        self.detector = self.recognizer = None
        self.ready, self.error = False, "Models not loaded yet"
        self.size = (0, 0)
        # Gallery is swapped in as ONE tuple so the camera thread never sees a half-updated gallery.
        self.gallery = ([], [], np.zeros((0, 128), np.float32), [])   # ids, names, mean templates, samples

    # -- loading ---------------------------------------------------------------------
    def load(self):
        if cv2 is None:
            self.ready, self.error = False, "OpenCV (cv2) is not installed."
            return False
        if not hasattr(cv2, "FaceDetectorYN") or not hasattr(cv2, "FaceRecognizerSF"):
            self.ready, self.error = False, f"OpenCV {cv2.__version__} is too old. Install opencv-python>=4.8."
            return False
        if ModelManager.missing():
            self.ready, self.error = False, "Missing model files: " + ", ".join(
                MODELS[k]["file"] for k in ModelManager.missing())
            return False
        try:
            with self.lock:
                self.detector = cv2.FaceDetectorYN.create(str(ModelManager.path("yunet")), "", (320, 320),
                                                          0.85, 0.3, 500)
                self.recognizer = cv2.FaceRecognizerSF.create(str(ModelManager.path("sface")), "")
            self.ready, self.error = True, ""
        except Exception as e:  # noqa
            self.ready, self.error = False, f"Could not load models: {e}"
            self.db.alert("Model error", "Failed to load ONNX models", str(e))
        return self.ready

    def reload_gallery(self):
        data = self.db.load_gallery()
        ids, names, means, samples = [], [], [], []
        for pid, (name, embs) in data.items():
            arr = np.array([self._unit(e) for e in embs], np.float32)
            ids.append(pid); names.append(name); samples.append(arr)
            means.append(self._unit(arr.mean(axis=0)))
        self.gallery = (ids, names, np.array(means, np.float32) if means else np.zeros((0, 128), np.float32),
                        samples)

    @property
    def ids(self):
        return self.gallery[0]

    # -- helpers -----------------------------------------------------------------------
    @staticmethod
    def _unit(v):
        v = np.asarray(v, np.float32).flatten()
        n = np.linalg.norm(v)
        return v / n if n > 0 else v

    def detect(self, frame):
        """-> ndarray (n, 15) of faces [x, y, w, h, 5 landmarks (10 values), score]"""
        h, w = frame.shape[:2]
        with self.lock:
            if self.size != (w, h):
                self.detector.setInputSize((w, h))
                self.size = (w, h)
            _, faces = self.detector.detect(frame)
        return faces if faces is not None else np.zeros((0, 15), np.float32)

    def embed(self, frame, face):
        with self.lock:
            aligned = self.recognizer.alignCrop(frame, np.asarray(face, np.float32))
            feat = self.recognizer.feature(aligned)
        return self._unit(feat)

    def quality(self, frame, face):
        """Reject tiny, blurry, dark/over-exposed or partly out-of-frame faces. -> (ok, message)"""
        min_face = safe_int(self.db.get("min_face"), 70)
        x, y, w, h = [float(v) for v in face[:4]]
        fh, fw = frame.shape[:2]
        if min(w, h) < min_face:
            return False, "Too far / too small"
        if x < -5 or y < -5 or x + w > fw + 5 or y + h > fh + 5:
            return False, "Face cut off"
        crop = frame[max(0, int(y)):int(y + h), max(0, int(x)):int(x + w)]
        if crop.size == 0:
            return False, "Bad crop"
        gray = cv2.cvtColor(crop, cv2.COLOR_BGR2GRAY)
        if cv2.Laplacian(gray, cv2.CV_64F).var() < 15:
            return False, "Blurry"
        m = gray.mean()
        if m < 40:
            return False, "Too dark"
        if m > 225:
            return False, "Too bright"
        return True, "OK"

    def match(self, emb):
        """Best gallery match -> (person_id or None, name, score). Score blends the
        similarity to the person's averaged template and to their best single sample."""
        ids, names, means, samples = self.gallery
        best = (None, "Unknown", -1.0)
        for i, pid in enumerate(ids):
            s_mean = float(means[i] @ emb)
            s_max = float((samples[i] @ emb).max())
            score = 0.5 * s_mean + 0.5 * s_max
            if score > best[2]:
                best = (pid, names[i], score)
        if best[0] is None:
            return None, "Unknown", 0.0
        if best[2] < safe_float(self.db.get("threshold"), 0.363):
            return None, "Unknown", best[2]
        return best

    def analyse(self, frame, recognise=True, tracker=None):
        """Detect every face in a frame; optionally recognise each. Runs in the camera thread."""
        results = []
        faces = self.detect(frame)
        motion = tracker.update(frame, [f[:4] for f in faces]) if (tracker and len(faces)) else [True] * len(faces)
        for f, moving in zip(faces, motion):
            x, y, w, h = [int(v) for v in f[:4]]
            ok, msg = self.quality(frame, f)
            r = dict(box=(x, y, w, h), face=f, ok=ok, msg=msg, pid=None, name="Unknown", score=0.0,
                     moving=bool(moving))
            if recognise and ok and self.ids:
                try:
                    r["pid"], r["name"], r["score"] = self.match(self.embed(frame, f))
                except Exception:  # noqa
                    r["ok"], r["msg"] = False, "Recognition error"
                    log_exc("recognise")
            results.append(r)
        return results


class CameraThread(threading.Thread):
    """Reads frames (and runs an optional analysis function) off the GUI thread.
    The GUI only ever *polls* latest(); it never touches the capture object."""

    def __init__(self, index, resolution, analyser=None):
        super().__init__(daemon=True)
        self.index, self.analyser = index, analyser
        self.w, self.h = [int(v) for v in resolution.split("x")]
        self.stop_flag = threading.Event()
        self.lock = threading.Lock()
        self._frame, self._results, self.seq = None, [], 0
        self.error, self.opened, self.fps = "", False, 0.0

    def run(self):
        cap = None
        try:
            cap = cv2.VideoCapture(self.index, cv2.CAP_DSHOW) if os.name == "nt" else cv2.VideoCapture(self.index)
            if not cap.isOpened():
                self.error = f"Cannot open camera {self.index}. Is it in use or disconnected?"
                return
            cap.set(cv2.CAP_PROP_FRAME_WIDTH, self.w)
            cap.set(cv2.CAP_PROP_FRAME_HEIGHT, self.h)
            self.opened, fails, last_an, t0, n = True, 0, 0.0, time.time(), 0
            results = []
            while not self.stop_flag.is_set():
                ok, frame = cap.read()
                if not ok or frame is None:
                    fails += 1
                    if fails > 30:
                        self.error = "Camera disconnected (no frames received)."
                        return
                    time.sleep(0.03)
                    continue
                fails = 0
                if self.analyser and time.time() - last_an > 0.07:     # ~14 analyses per second max
                    last_an = time.time()
                    try:
                        results = self.analyser(frame)
                    except Exception as e:  # noqa
                        results = []
                        self.error = f"Analysis error: {e}"
                        log_exc("camera analyse")
                with self.lock:
                    self._frame, self._results = frame, results
                    self.seq += 1
                n += 1
                if time.time() - t0 >= 1:
                    self.fps, n, t0 = n / (time.time() - t0), 0, time.time()
        except Exception as e:  # noqa
            self.error = f"Camera error: {e}"
        finally:
            if cap is not None:
                cap.release()           # always release the device

    def latest(self):
        with self.lock:
            return (None if self._frame is None else self._frame.copy()), list(self._results), self.seq

    def stop(self):
        self.stop_flag.set()
        if self.is_alive() and threading.current_thread() is not self:
            self.join(timeout=3)


def probe_cameras(max_index=4):
    """Return the camera indexes that open successfully (run in a background thread)."""
    found = []
    for i in range(max_index + 1):
        cap = cv2.VideoCapture(i, cv2.CAP_DSHOW) if os.name == "nt" else cv2.VideoCapture(i)
        if cap.isOpened():
            found.append(i)
        cap.release()
    return found


# ----------------------------------------------------------------------------
# 4. ATTENDANCE (check-in / check-out rules)
# ----------------------------------------------------------------------------
class AttendanceService:
    def __init__(self, db):
        self.db = db

    def grace(self):
        return safe_int(self.db.get("late_grace"), 10)

    def find_slot(self, class_id, when=None):
        """Timetable entry of this class that is running now (or starts within 30 minutes)."""
        when = when or datetime.now()
        if not class_id:
            return None
        cur = when.hour * 60 + when.minute
        for r in self.db.timetable(when.weekday()):
            if r["class_id"] == class_id and hm_to_min(r["start_time"]) - 30 <= cur <= hm_to_min(r["end_time"]):
                return r
        return None

    def context(self, class_id=0, session_id=0, location_id=0, slot_id=0):
        return dict(class_id=class_id or 0, session_id=session_id or 0, location_id=location_id or 0,
                    slot_id=slot_id or 0)

    def mark_check_in(self, pid, name, ctx, similarity, source="Auto", when=None):
        """-> ('created'|'duplicate', record_row). Duplicates are blocked by a UNIQUE constraint."""
        when = when or datetime.now()
        slot = self.db.timetable_entry(ctx["slot_id"]) if ctx["slot_id"] else None
        sched = None
        if slot:
            sched = datetime.combine(when.date(), datetime.strptime(slot["start_time"], "%H:%M").time())
        status = "Late" if sched and when > sched + timedelta(minutes=self.grace()) else "Present"
        cname = (self.db.get_class(ctx["class_id"]) or {"name": ""})["name"] if ctx["class_id"] else ""
        sname = self.db.name_of("sessions", ctx["session_id"])
        lname = self.db.name_of("locations", ctx["location_id"])
        ts, d = when.strftime("%Y-%m-%d %H:%M:%S"), when.strftime("%Y-%m-%d")
        with self.db.lock:
            try:
                cur = self.db.conn.execute(
                    """INSERT INTO attendance_records(person_id,person_name,class_id,class_name,session_id,
                       session_name,slot_id,location_name,att_date,check_in,status,similarity,source,scheduled_start)
                       VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                    (pid, name, ctx["class_id"], cname, ctx["session_id"], sname, ctx["slot_id"], lname, d, ts,
                     status, similarity, source, sched.strftime("%H:%M") if sched else None))
                rid = cur.lastrowid
                self.db.conn.execute("INSERT INTO attendance_events(record_id,event_type,ts,similarity,source) "
                                     "VALUES(?,?,?,?,?)", (rid, "check_in", ts, similarity, source))
                self.db.conn.commit()
            except sqlite3.IntegrityError:
                self.db.conn.rollback()
                return "duplicate", self._find(pid, d, ctx)
        return "created", self.db.q1("SELECT * FROM attendance_records WHERE id=?", (rid,))

    def _find(self, pid, d, ctx):
        return self.db.q1("""SELECT * FROM attendance_records WHERE person_id=? AND att_date=? AND class_id=?
                             AND session_id=? AND slot_id=?""",
                          (pid, d, ctx["class_id"], ctx["session_id"], ctx["slot_id"]))

    def mark_check_out(self, pid, ctx, similarity, source="Auto", when=None):
        """-> (code, record). code: ok | no_checkin | already | too_soon"""
        when = when or datetime.now()
        d = when.strftime("%Y-%m-%d")
        rec = self._find(pid, d, ctx)
        if rec is None and not ctx["class_id"]:        # no class chosen: use the latest open record today
            rec = self.db.q1("SELECT * FROM attendance_records WHERE person_id=? AND att_date=? AND check_out IS NULL "
                             "ORDER BY check_in DESC", (pid, d))
        if rec is None:
            return "no_checkin", None
        if rec["check_out"]:
            return "already", rec
        cin = parse_dt(rec["check_in"])
        if cin and (when - cin).total_seconds() < safe_int(self.db.get("checkout_min_minutes"), 1) * 60:
            return "too_soon", rec
        ts = when.strftime("%Y-%m-%d %H:%M:%S")
        self.db.transaction([
            ("UPDATE attendance_records SET check_out=?, checkout_source=? WHERE id=?", (ts, source, rec["id"])),
            ("INSERT INTO attendance_events(record_id,event_type,ts,similarity,source) VALUES(?,?,?,?,?)",
             (rec["id"], "check_out", ts, similarity, source))])
        return "ok", self.db.q1("SELECT * FROM attendance_records WHERE id=?", (rec["id"],))

    def manual_checkout(self, record_id, when):
        """Authorised manual check-out at an explicit time. -> (ok, message)"""
        rec = self.db.q1("SELECT * FROM attendance_records WHERE id=?", (record_id,))
        if not rec:
            return False, "Record not found."
        cin = parse_dt(rec["check_in"])
        if when <= cin:
            return False, "Check-out time must be after the check-in time."
        ts = when.strftime("%Y-%m-%d %H:%M:%S")
        self.db.transaction([
            ("UPDATE attendance_records SET check_out=?, checkout_source='Manual entry' WHERE id=?", (ts, record_id)),
            ("INSERT INTO attendance_events(record_id,event_type,ts,similarity,source) VALUES(?,?,?,?,?)",
             (record_id, "check_out", ts, None, "Manual entry"))])
        return True, "Check-out saved."

    def today_count(self, ctx=None):
        d = date.today().strftime("%Y-%m-%d")
        if ctx is None:
            return self.db.scalar("SELECT COUNT(DISTINCT person_id) FROM attendance_records WHERE att_date=?", (d,))
        return self.db.scalar("""SELECT COUNT(*) FROM attendance_records WHERE att_date=? AND class_id=?
                                 AND session_id=? AND slot_id=?""",
                              (d, ctx["class_id"], ctx["session_id"], ctx["slot_id"]))


# ----------------------------------------------------------------------------
# 5. SCHEDULE + REPORTS + ANALYTICS
# ----------------------------------------------------------------------------
EXP_COLS = ["date", "class_id", "class_name", "slot_id", "start_time", "session_name", "person_id", "name",
            "department"]


class ReportService:
    """All attendance maths lives here so every page (and the exports) agree with each other."""

    def __init__(self, db):
        self.db = db

    # -- what SHOULD have happened: timetable x class enrollment -------------------------
    def expected(self, start, end, person_id=None, class_id=None, dept=None):
        """One row per (date, class, person) that was scheduled. Future dates are never included, and
        today's classes only count once they have started."""
        end = min(end, date.today())
        empty = pd.DataFrame(columns=EXP_COLS)
        if start > end:
            return empty
        tt = self.db.df("""SELECT t.id slot_id, t.class_id, t.day_of_week dow, t.start_time, c.name class_name,
                           COALESCE(s.name,'(none)') session_name FROM timetable t
                           JOIN classes c ON c.id=t.class_id LEFT JOIN sessions s ON s.id=t.session_id""")
        en = self.db.df("""SELECT e.class_id, p.person_id, p.name, p.department FROM class_enrollment e
                           JOIN people p ON p.person_id=e.person_id""")
        if class_id:
            tt = tt[tt.class_id == class_id]
        if person_id:
            en = en[en.person_id == person_id]
        if dept:
            en = en[en.department == dept]
        if tt.empty or en.empty:
            return empty
        dates = pd.DataFrame({"d": pd.date_range(start, end)})
        dates["dow"] = dates.d.dt.dayofweek
        x = dates.merge(tt, on="dow").merge(en, on="class_id")
        x["date"] = x.d.dt.strftime("%Y-%m-%d")
        today_s, now_hm = date.today().strftime("%Y-%m-%d"), datetime.now().strftime("%H:%M")
        x = x[~((x.date == today_s) & (x.start_time > now_hm))]
        x = x.sort_values(["date", "start_time"]).drop_duplicates(["date", "class_id", "person_id"])
        return x[EXP_COLS].reset_index(drop=True)

    def units(self, start, end, person_id=None, class_id=None, dept=None):
        """Scheduled (date, class, person) units with a `result`:
             Present / Late  - an attendance record exists
             Absent          - attendance WAS taken for that class that day, but this person has no record
             No data         - nobody has any record for that class that day (attendance probably not taken),
                               so absence cannot be confirmed."""
        exp = self.expected(start, end, person_id, class_id, dept)
        if exp.empty:
            return exp.assign(result=pd.Series(dtype=str))
        att = self.db.df("""SELECT person_id, att_date, class_id, status att_status, check_in FROM attendance_records
                            WHERE att_date BETWEEN ? AND ?""", (str(start), str(end)))
        taken = set(zip(att.att_date, att.class_id))
        own = (att.sort_values("check_in").drop_duplicates(["person_id", "att_date", "class_id"])
               .rename(columns={"att_date": "date"}))
        exp = exp.merge(own[["person_id", "date", "class_id", "att_status"]], on=["person_id", "date", "class_id"],
                        how="left")
        exp["result"] = [a if isinstance(a, str) else ("Absent" if (d, c) in taken else "No data")
                         for a, d, c in zip(exp.att_status, exp.date, exp.class_id)]
        return exp.drop(columns=["att_status"])

    def count_nodata_as_absent(self):
        return self.db.get("count_nodata_absent") == "1"

    def pct(self, present, absent, nodata):
        """Attendance % - days without data are excluded unless the 'count as absent' setting is on."""
        denom = present + absent + (nodata if self.count_nodata_as_absent() else 0)
        return None if denom == 0 else round(100.0 * present / denom, 1)

    # -- monthly report for one person ----------------------------------------------------
    def monthly(self, person_id, year, month):
        person = self.db.get_person(person_id)
        if person is None:
            return None
        first = date(year, month, 1)
        last = date(year, month, calendar.monthrange(year, month)[1])
        units = self.units(first, last, person_id=person_id)
        rec = self.db.df("""SELECT * FROM attendance_records WHERE person_id=? AND att_date BETWEEN ? AND ?
                            ORDER BY check_in""", (person_id, str(first), str(last)))
        classes = self.db.q("""SELECT c.name FROM class_enrollment e JOIN classes c ON c.id=e.class_id
                               WHERE e.person_id=?""", (person_id,))
        rows, sessions = [], []
        tot_sec, valid_days, missing_out = 0, 0, 0
        present = late = absent = nodata = sched_present = extra = 0
        for d in pd.date_range(first, last):
            ds = d.strftime("%Y-%m-%d")
            du, dr = units[units.date == ds], rec[rec.att_date == ds]
            scheduled = len(du) > 0
            if not len(dr) and not scheduled:
                continue
            secs, miss = 0, 0
            for _, r in dr.iterrows():
                a, b = parse_dt(r.check_in), parse_dt(r.check_out)
                if a and b and b > a:
                    secs += (b - a).total_seconds()
                else:
                    miss += 1
            valid = len(dr) - miss
            if len(dr):
                present += 1
                is_late = dr.iloc[0].status == "Late"          # first session attended that day decides
                late += int(is_late)
                status = "Late" if is_late else "Present"
                if scheduled:
                    sched_present += 1
                else:
                    extra += 1
            elif (du.result == "Absent").any():
                status, absent = "Absent", absent + 1
            else:
                status, nodata = "No data", nodata + 1
            if valid:
                tot_sec += secs
                valid_days += 1
            missing_out += miss
            rows.append(dict(date=ds, weekday=d.strftime("%a"), status=status,
                             classes=", ".join(sorted(set(du.class_name)) if scheduled else
                                               sorted({c or "-" for c in dr.class_name})),
                             sessions=len(dr), first_in=dr.iloc[0].check_in[11:16] if len(dr) else "",
                             last_out=(max(x for x in dr.check_out if isinstance(x, str))[11:16]
                                       if len(dr) and dr.check_out.notna().any() else ""),
                             seconds=secs if valid else None, scheduled=scheduled))
        for _, r in rec.iterrows():
            a, b = parse_dt(r.check_in), parse_dt(r.check_out)
            sessions.append(dict(date=r.att_date, class_name=r.class_name or "-", session=r.session_name or "-",
                                 location=r.location_name or "-", check_in=r.check_in[11:19],
                                 check_out=r.check_out[11:19] if isinstance(r.check_out, str) else "",
                                 seconds=(b - a).total_seconds() if a and b and b > a else None,
                                 status=r.status))
        scheduled_days = sched_present + absent + nodata
        if valid_days == 0:
            hours_txt, avg_txt = "Not available", "Not available"
        else:
            hours_txt = fmt_duration(tot_sec) + (f" (partial: {missing_out} session(s) without check-out)"
                                                 if missing_out else "")
            avg_txt = fmt_duration(tot_sec / valid_days)
        summary = dict(scheduled_days=scheduled_days, present_days=present, late_days=late, absent_days=absent,
                       no_data_days=nodata, extra_present=extra, percentage=self.pct(sched_present, absent, nodata),
                       total_hours=hours_txt, avg_hours=avg_txt, total_seconds=tot_sec if valid_days else None,
                       missing_checkouts=missing_out)
        return dict(person=person, year=year, month=month, month_name=calendar.month_name[month], rows=rows,
                    sessions=sessions, summary=summary, classes=", ".join(r[0] for r in classes) or "-")

    # -- analytics ------------------------------------------------------------------------------
    def per_person(self, units):
        """Per-person present / scheduled counts (counted per class-day)."""
        if units.empty:
            return pd.DataFrame(columns=["person_id", "name", "present", "scheduled", "pct"])
        out = []
        for (pid, name), g in units.groupby(["person_id", "name"]):
            p = int(g.result.isin(["Present", "Late"]).sum())
            a, n = int((g.result == "Absent").sum()), int((g.result == "No data").sum())
            sched = p + a + (n if self.count_nodata_as_absent() else 0)
            out.append(dict(person_id=pid, name=name, present=p, scheduled=sched,
                            pct=self.pct(p, a, n)))
        return pd.DataFrame(out)

    def group_pct(self, units, col):
        if units.empty:
            return pd.DataFrame(columns=[col, "present", "late", "absent", "pct"])
        out = []
        for key, g in units.groupby(col):
            p = int(g.result.isin(["Present", "Late"]).sum())
            out.append(dict(**{col: key or "(none)"}, present=p, late=int((g.result == "Late").sum()),
                            absent=int((g.result == "Absent").sum()),
                            pct=self.pct(p, int((g.result == "Absent").sum()), int((g.result == "No data").sum()))))
        return pd.DataFrame(out)

    def daily_pct(self, units):
        if units.empty:
            return pd.DataFrame(columns=["date", "pct"])
        out = [dict(date=d, pct=self.pct(int(g.result.isin(["Present", "Late"]).sum()),
                                         int((g.result == "Absent").sum()), int((g.result == "No data").sum())))
               for d, g in units.groupby("date")]
        return pd.DataFrame(out).dropna()

    def heatmap(self, mode, start, end):
        """-> (matrix, row_labels, col_labels, title) built from real check-in timestamps."""
        df = self.db.df("SELECT check_in FROM attendance_records WHERE att_date BETWEEN ? AND ?",
                        (str(start), str(end)))
        ts = pd.to_datetime(df.check_in) if len(df) else pd.Series(dtype="datetime64[ns]")
        if mode == "hour":
            m = np.zeros((7, 24))
            for t in ts:
                m[t.dayofweek, t.hour] += 1
            return m, [d[:3] for d in DAYS], [f"{h:02d}" for h in range(24)], "Check-ins by hour of day and weekday"
        if mode == "day":
            months = sorted({t.strftime("%Y-%m") for t in ts})
            m = np.zeros((max(len(months), 1), 31))
            for t in ts:
                m[months.index(t.strftime("%Y-%m")), t.day - 1] += 1
            return m, months or [""], [str(i) for i in range(1, 32)], "Check-ins by month and day of month"
        weeks = sorted({(t - timedelta(days=t.dayofweek)).strftime("%Y-%m-%d") for t in ts})
        m = np.zeros((max(len(weeks), 1), 7))
        for t in ts:
            m[weeks.index((t - timedelta(days=t.dayofweek)).strftime("%Y-%m-%d")), t.dayofweek] += 1
        return m, weeks or [""], [d[:3] for d in DAYS], "Weekly pattern (week starting ... x weekday)"

    # -- dashboard -------------------------------------------------------------------------------
    def dashboard(self):
        today = date.today()
        ts = str(today)
        people = self.db.scalar("SELECT COUNT(*) FROM people")
        marked = self.db.scalar("SELECT COUNT(DISTINCT person_id) FROM attendance_records WHERE att_date=?", (ts,))
        u = self.units(today, today)
        if len(u):
            p = int(u.result.isin(["Present", "Late"]).sum())
            pct_txt = f"{100.0 * p / len(u):.0f}%"
            pct_sub = f"{p} of {len(u)} scheduled so far"
        elif people:
            pct_txt, pct_sub = f"{100.0 * marked / people:.0f}%", "of all registered (no timetable today)"
        else:
            pct_txt, pct_sub = "-", "No people registered"
        late = self.db.scalar("SELECT COUNT(*) FROM attendance_records WHERE att_date=? AND status='Late'", (ts,))
        out_ = self.db.scalar("SELECT COUNT(*) FROM attendance_records WHERE att_date=? AND check_out IS NOT NULL",
                              (ts,))
        trend = []
        for i in range(6, -1, -1):
            d = today - timedelta(days=i)
            trend.append((d.strftime("%a %d"), self.db.scalar(
                "SELECT COUNT(DISTINCT person_id) FROM attendance_records WHERE att_date=?", (str(d),))))
        return dict(
            people=people, marked=marked, pct_txt=pct_txt, pct_sub=pct_sub,
            records=self.db.scalar("SELECT COUNT(*) FROM attendance_records"),
            unknown=self.db.scalar("SELECT COUNT(*) FROM alerts WHERE type='Unknown face' AND ts LIKE ?",
                                   (ts + "%",)),
            classes=self.db.scalar("SELECT COUNT(*) FROM classes"),
            sessions=self.db.scalar("""SELECT COUNT(*) FROM (SELECT DISTINCT att_date, class_id, session_id, slot_id
                                       FROM attendance_records)"""),
            late=late, checked_out=out_, on_time=self.db.scalar(
                "SELECT COUNT(*) FROM attendance_records WHERE att_date=? AND status='Present'", (ts,)),
            absent=int((u.result == "Absent").sum()) if len(u) else 0,
            nodata=int((u.result == "No data").sum()) if len(u) else 0, trend=trend, next_class=self.next_class())

    def next_class(self):
        """Next timetable entry from now (today first, then the following days)."""
        now = datetime.now()
        for add in range(0, 8):
            d = now + timedelta(days=add)
            for r in self.db.timetable(d.weekday()):
                if add > 0 or r["start_time"] >= now.strftime("%H:%M"):
                    return r, d.date()
        return None, None

    # -- absentee summary ----------------------------------------------------------------------
    def absentee_summary(self, day, scope="All"):
        """scope: 'All' | ('class', id) | ('dept', name). -> list of per-class dicts."""
        cid = scope[1] if isinstance(scope, tuple) and scope[0] == "class" else None
        dept = scope[1] if isinstance(scope, tuple) and scope[0] == "dept" else None
        u = self.units(day, day, class_id=cid, dept=dept)
        out = []
        for (cname, sess), g in u.groupby(["class_name", "session_name"]) if len(u) else []:
            present = g[g.result.isin(["Present", "Late"])]
            absent = g[g.result == "Absent"]
            nodata = len(g[g.result == "No data"])
            out.append(dict(class_name=cname, session=sess, total=len(g), present=len(present),
                            late=int((g.result == "Late").sum()), absent=len(absent),
                            not_recorded=nodata == len(g),
                            pct=self.pct(len(present), len(absent), nodata),
                            absent_people=[(r.person_id, r["name"]) for _, r in absent.iterrows()],
                            late_people=[(r.person_id, r["name"]) for _, r in g[g.result == "Late"].iterrows()]))
        return out

    def format_absentee(self, day, summary):
        org = self.db.get("org_name")
        lines = [f"{org} - Daily attendance summary", f"Date: {day:%A, %d %B %Y}", ""]
        if not summary:
            lines.append("No scheduled classes with enrolled people were found for this date.")
        for s in summary:
            lines.append(f"Class: {s['class_name']}  |  Session: {s['session']}")
            if s["not_recorded"]:
                lines.append(f"  {s['total']} people scheduled. No attendance was recorded for this class, "
                             f"so absences cannot be confirmed.")
            else:
                pct = "n/a" if s["pct"] is None else f"{s['pct']}%"
                lines.append(f"  Scheduled: {s['total']}  Present: {s['present']}  Late: {s['late']}  "
                             f"Absent: {s['absent']}  Attendance: {pct}")
                if s["absent_people"]:
                    lines.append("  Absent: " + "; ".join(f"{n} ({i})" for i, n in s["absent_people"]))
            lines.append("")
        return "\n".join(lines).strip()

    def parent_message(self, person_id, day):
        p = self.db.get_person(person_id)
        u = self.units(day, day, person_id=person_id)
        recs = self.db.q("SELECT * FROM attendance_records WHERE person_id=? AND att_date=? ORDER BY check_in",
                         (person_id, str(day)))
        org = self.db.get("org_name")
        lines = [f"{org} - Attendance update", f"Student: {p['name']} ({p['person_id']})", f"Date: {day:%d %B %Y}"]
        shown = set()
        for _, r in u.iterrows():
            shown.add(r.class_id)
            res = {"Present": "Present", "Late": "Present - arrived late", "Absent": "Absent",
                   "No data": "Attendance not recorded"}[r.result]
            lines.append(f"- {r.class_name} ({r.session_name}): {res}")
        for r in recs:
            if r["class_id"] not in shown:
                lines.append(f"- {r['class_name'] or 'General'} ({r['session_name'] or '-'}): "
                             f"{'Present - arrived late' if r['status'] == 'Late' else 'Present'}")
        if len(lines) == 3:
            lines.append("- No attendance information is available for this date.")
        return "\n".join(lines)

    # -- exports ------------------------------------------------------------------------------------
    def export_pdf(self, rep, path):
        if rl_colors is None:
            raise RuntimeError("ReportLab is not installed (pip install reportlab).")
        org, p, s = self.db.get("org_name"), rep["person"], rep["summary"]
        ss = getSampleStyleSheet()
        h1 = ParagraphStyle("h1", parent=ss["Title"], fontSize=18, textColor=rl_colors.HexColor("#0F172A"))
        small = ParagraphStyle("small", parent=ss["Normal"], fontSize=8, textColor=rl_colors.grey)
        doc = SimpleDocTemplate(str(path), pagesize=A4, leftMargin=15 * mm, rightMargin=15 * mm,
                                topMargin=14 * mm, bottomMargin=14 * mm, title="Monthly Attendance Report")
        accent = rl_colors.HexColor("#0F766E")

        def table(data, widths, header=True, zebra=True):
            t = RLTable(data, colWidths=widths, repeatRows=1 if header else 0)
            st = [("FONTSIZE", (0, 0), (-1, -1), 8.5), ("GRID", (0, 0), (-1, -1), 0.4, rl_colors.HexColor("#CBD5E1")),
                  ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("TOPPADDING", (0, 0), (-1, -1), 3),
                  ("BOTTOMPADDING", (0, 0), (-1, -1), 3)]
            if header:
                st += [("BACKGROUND", (0, 0), (-1, 0), accent), ("TEXTCOLOR", (0, 0), (-1, 0), rl_colors.white),
                       ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold")]
            if zebra:
                for i in range(1, len(data)):
                    if i % 2 == 0:
                        st.append(("BACKGROUND", (0, i), (-1, i), rl_colors.HexColor("#F1F5F9")))
            t.setStyle(TableStyle(st))
            return t

        pct = "N/A" if s["percentage"] is None else f"{s['percentage']}%"
        el = [Paragraph(org, h1), Paragraph("Monthly Attendance Report", ss["Heading2"]), Spacer(1, 4)]
        el.append(table([["Person ID", p["person_id"], "Name", p["name"]],
                         ["Class", rep["classes"], "Department", p["department"] or "-"],
                         ["Period", f"{rep['month_name']} {rep['year']}", "Role", p["role"] or "-"]],
                        [30 * mm, 55 * mm, 30 * mm, 55 * mm], header=False, zebra=False))
        el += [Spacer(1, 8), Paragraph("Summary", ss["Heading3"])]
        el.append(table([["Scheduled days", "Present", "Absent (confirmed)", "Late", "No data", "Attendance"],
                         [s["scheduled_days"], s["present_days"], s["absent_days"], s["late_days"],
                          s["no_data_days"], pct]], [29 * mm] * 6))
        el.append(Spacer(1, 4))
        el.append(Paragraph(f"Total hours attended: <b>{s['total_hours']}</b> &nbsp;&nbsp; "
                            f"Average per day with check-out: <b>{s['avg_hours']}</b>", ss["Normal"]))
        el.append(Paragraph("Absent = attendance was taken for the class that day and no record exists for this "
                            "person. 'No data' = no attendance was recorded for the class, so absence is not "
                            "confirmed.", small))
        el += [Spacer(1, 8), Paragraph("Date-wise attendance", ss["Heading3"])]
        data = [["Date", "Day", "Status", "Classes", "Sessions", "In", "Out", "Hours"]]
        for r in rep["rows"]:
            data.append([r["date"], r["weekday"], r["status"], Paragraph(r["classes"] or "-", ss["BodyText"]),
                         r["sessions"], r["first_in"], r["last_out"],
                         fmt_duration(r["seconds"]) if r["seconds"] is not None else "N/A"])
        if len(data) == 1:
            data.append(["No attendance or scheduled days in this month", "", "", "", "", "", "", ""])
        el.append(table(data, [22 * mm, 12 * mm, 22 * mm, 50 * mm, 16 * mm, 13 * mm, 13 * mm, 22 * mm]))
        if self.db.get("report_signature") == "1":
            el += [Spacer(1, 26), table([["______________________", "", "______________________"],
                                         ["Class teacher / Manager", "", "Date"]],
                                        [60 * mm, 50 * mm, 60 * mm], header=False, zebra=False)]
        el += [Spacer(1, 10), Paragraph(f"{self.db.get('report_footer')} - {datetime.now():%d %b %Y %H:%M}", small)]
        doc.build(el)

    def export_excel(self, rep, path):
        if openpyxl is None:
            raise RuntimeError("openpyxl is not installed (pip install openpyxl).")
        p, s = rep["person"], rep["summary"]
        wb = openpyxl.Workbook()
        head_fill = PatternFill("solid", fgColor="0F766E")
        key_fill = PatternFill("solid", fgColor="CCFBF1")
        thin = Side(style="thin", color="CBD5E1")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        def header(ws, row, cols):
            for i, c in enumerate(cols, 1):
                cell = ws.cell(row=row, column=i, value=c)
                cell.font, cell.fill, cell.border = Font(bold=True, color="FFFFFF"), head_fill, border
                cell.alignment = Alignment(horizontal="center")

        def widths(ws, w):
            for i, x in enumerate(w, 1):
                ws.column_dimensions[get_column_letter(i)].width = x

        ws = wb.active
        ws.title = "Summary"
        ws["A1"] = self.db.get("org_name")
        ws["A1"].font = Font(bold=True, size=16)
        ws["A2"] = f"Monthly Attendance Report - {rep['month_name']} {rep['year']}"
        ws["A2"].font = Font(bold=True, size=12)
        items = [("Person ID", p["person_id"]), ("Name", p["name"]), ("Class", rep["classes"]),
                 ("Department", p["department"] or "-"), ("Scheduled days", s["scheduled_days"]),
                 ("Present days", s["present_days"]), ("Absent days (confirmed)", s["absent_days"]),
                 ("Late days", s["late_days"]), ("Days with no data", s["no_data_days"]),
                 ("Attendance %", s["percentage"] if s["percentage"] is not None else "N/A"),
                 ("Total hours attended", s["total_hours"]), ("Average hours per day", s["avg_hours"])]
        for i, (k, v) in enumerate(items, start=4):
            a, b = ws.cell(row=i, column=1, value=k), ws.cell(row=i, column=2, value=v)
            a.font, a.border, b.border = Font(bold=True), border, border
            if i >= 8:
                b.fill = key_fill
                b.font = Font(bold=True)
        widths(ws, [28, 60])
        ws2 = wb.create_sheet("Date-wise")
        header(ws2, 1, ["Date", "Day", "Status", "Classes", "Sessions", "First check-in", "Last check-out", "Hours"])
        for r in rep["rows"]:
            ws2.append([datetime.strptime(r["date"], "%Y-%m-%d"), r["weekday"], r["status"], r["classes"],
                        r["sessions"], r["first_in"], r["last_out"],
                        round(r["seconds"] / 3600, 2) if r["seconds"] is not None else "Not available"])
        for row in ws2.iter_rows(min_row=2):
            row[0].number_format = "yyyy-mm-dd"
            row[7].number_format = "0.00"
            fill = {"Absent": "FECACA", "Late": "FDE68A", "No data": "E2E8F0"}.get(row[2].value)
            for c in row:
                c.border = border
            if fill:
                row[2].fill = PatternFill("solid", fgColor=fill)
        widths(ws2, [13, 7, 11, 34, 10, 14, 14, 16])
        ws3 = wb.create_sheet("Session-wise")
        header(ws3, 1, ["Date", "Class", "Session", "Location", "Check-in", "Check-out", "Hours", "Status"])
        for r in rep["sessions"]:
            ws3.append([datetime.strptime(r["date"], "%Y-%m-%d"), r["class_name"], r["session"], r["location"],
                        r["check_in"], r["check_out"],
                        round(r["seconds"] / 3600, 2) if r["seconds"] is not None else "Not available", r["status"]])
        for row in ws3.iter_rows(min_row=2):
            row[0].number_format = "yyyy-mm-dd"
            row[6].number_format = "0.00"
            for c in row:
                c.border = border
        widths(ws3, [13, 26, 20, 18, 11, 11, 16, 10])
        for w in (ws2, ws3):
            w.freeze_panes = "A2"
        wb.save(str(path))


# ----------------------------------------------------------------------------
# 6. NOTIFICATIONS  (SMTP email + Twilio WhatsApp)
# ----------------------------------------------------------------------------
class CredentialStore:
    """Secrets are NEVER written to SQLite. Lookup order: environment variable -> OS keyring (if the optional
    `keyring` package is installed) -> value typed this session (kept in memory only)."""
    ENV = {"smtp_password": "ATTENDANCE_SMTP_PASSWORD", "twilio_token": "TWILIO_AUTH_TOKEN",
           "twilio_sid": "TWILIO_ACCOUNT_SID"}
    SERVICE = "FaceAttendPro"
    memory = {}

    @classmethod
    def get(cls, name):
        v = os.environ.get(cls.ENV[name], "")
        if v:
            return v, "environment variable " + cls.ENV[name]
        if keyring is not None:
            try:
                v = keyring.get_password(cls.SERVICE, name)
                if v:
                    return v, "OS keyring"
            except Exception:  # noqa
                pass
        if cls.memory.get(name):
            return cls.memory[name], "this session only"
        return "", "not set"

    @classmethod
    def set(cls, name, value, persist=False):
        """-> message describing where it was kept."""
        cls.memory[name] = value
        if persist:
            if keyring is None:
                return "Kept for this session only (install 'keyring' to save it securely)."
            try:
                keyring.set_password(cls.SERVICE, name, value)
                return "Saved in the OS keyring."
            except Exception as e:  # noqa
                return f"Keyring unavailable ({e}); kept for this session only."
        return "Kept for this session only."

    @classmethod
    def clear(cls, name):
        cls.memory.pop(name, None)
        if keyring is not None:
            try:
                keyring.delete_password(cls.SERVICE, name)
            except Exception:  # noqa
                pass


class NotificationService:
    OK_STATUSES = ("accepted", "queued", "sent", "delivered", "read")

    def __init__(self, db):
        self.db = db

    # -- logging / de-duplication --------------------------------------------------------------
    def log(self, channel, recipient, subject, event_key, status, provider_id="", error=""):
        return self.db.x("""INSERT INTO notification_logs(ts,channel,recipient,subject,event_key,status,provider_id,
                            error) VALUES(?,?,?,?,?,?,?,?)""",
                         (now_str(), channel, recipient, subject, event_key, status, provider_id, error))

    def already_sent(self, event_key):
        if not event_key:
            return False
        return self.db.q1("SELECT 1 FROM notification_logs WHERE event_key=? AND status NOT IN ('failed','undelivered')",
                          (event_key,)) is not None

    # -- configuration helpers -------------------------------------------------------------------
    def email_ready(self):
        ns = self.db.get_ns
        return bool(ns("smtp_host") and ns("smtp_port") and ns("smtp_user")), "Fill in server, port and sender."

    def whatsapp_ready(self):
        sid = os.environ.get("TWILIO_ACCOUNT_SID") or self.db.get_ns("twilio_sid")
        tok, _ = CredentialStore.get("twilio_token")
        return bool(sid and tok and self.db.get_ns("twilio_from"))

    # -- SMTP ----------------------------------------------------------------------------------------
    def _smtp(self):
        ns = self.db.get_ns
        host, port, sec = ns("smtp_host").strip(), safe_int(ns("smtp_port"), 587), ns("smtp_security")
        if sec == "SSL":
            s = smtplib.SMTP_SSL(host, port, timeout=20, context=ssl.create_default_context())
        else:
            s = smtplib.SMTP(host, port, timeout=20)
            s.ehlo()
            if sec == "STARTTLS":
                s.starttls(context=ssl.create_default_context())
                s.ehlo()
        pwd, _ = CredentialStore.get("smtp_password")
        if pwd:
            s.login(ns("smtp_user"), pwd)
        return s

    def test_smtp(self):
        """Connect + log in without sending anything. -> (ok, message)"""
        ok, why = self.email_ready()
        if not ok:
            return False, why
        try:
            s = self._smtp()
            s.quit()
            return True, "Connected and authenticated with the SMTP server."
        except Exception as e:  # noqa
            return False, f"SMTP connection failed: {e}"

    def send_email(self, to, subject, body, event_key=None):
        """-> (ok, message). 'ok' means the SMTP server ACCEPTED the message - not that it was delivered."""
        if not EMAIL_RE.match(to or ""):
            return False, "Invalid recipient email address."
        ok, why = self.email_ready()
        if not ok:
            return False, why
        msg = EmailMessage()
        msg["From"], msg["To"], msg["Subject"] = self.db.get_ns("smtp_user"), to, subject
        msg.set_content(body)
        try:
            s = self._smtp()
            s.send_message(msg)
            s.quit()
            self.log("Email", to, subject, event_key, "accepted")
            return True, "Accepted by the SMTP server. (Delivery to the inbox cannot be confirmed by SMTP.)"
        except Exception as e:  # noqa
            self.log("Email", to, subject, event_key, "failed", error=str(e))
            self.db.alert("Notification error", f"Email to {to} failed", str(e))
            return False, f"Email failed: {e}"

    # -- Twilio WhatsApp ------------------------------------------------------------------------------
    def _twilio(self):
        try:
            from twilio.rest import Client
        except ImportError:
            raise RuntimeError("The 'twilio' package is not installed (pip install twilio).")
        sid = os.environ.get("TWILIO_ACCOUNT_SID") or self.db.get_ns("twilio_sid")
        tok, _ = CredentialStore.get("twilio_token")
        if not sid or not tok:
            raise RuntimeError("Twilio Account SID / Auth Token are not configured.")
        return Client(sid, tok), sid

    def test_twilio(self):
        try:
            client, sid = self._twilio()
            acc = client.api.accounts(sid).fetch()
            return True, f"Connected to Twilio account '{acc.friendly_name}' (status: {acc.status})."
        except Exception as e:  # noqa
            return False, f"Twilio connection failed: {e}"

    def send_whatsapp(self, to, body, subject="WhatsApp message", event_key=None):
        """-> (ok, message). Success means Twilio ACCEPTED/queued it; call check_status() later for delivery."""
        num = normalise_phone(to, self.db.get("default_cc"))
        if not num:
            return False, "Recipient must be an international number such as +919876543210."
        sender = self.db.get_ns("twilio_from").strip()
        if not sender:
            return False, "WhatsApp sender number is not configured."
        sender = sender if sender.startswith("whatsapp:") else "whatsapp:" + sender
        try:
            client, _ = self._twilio()
            m = client.messages.create(from_=sender, to="whatsapp:" + num, body=body)
            self.log("WhatsApp", num, subject, event_key, m.status or "queued", provider_id=m.sid)
            return True, (f"Twilio accepted the message (status: {m.status}). This is not proof of delivery - "
                          f"use 'Check delivery status' later.")
        except Exception as e:  # noqa
            self.log("WhatsApp", num, subject, event_key, "failed", error=str(e))
            self.db.alert("Notification error", f"WhatsApp to {num} failed", str(e))
            return False, f"WhatsApp failed: {e}"

    def check_status(self, log_id):
        """Ask Twilio for the real status of a logged WhatsApp message and store it."""
        r = self.db.q1("SELECT * FROM notification_logs WHERE id=?", (log_id,))
        if not r or r["channel"] != "WhatsApp" or not r["provider_id"]:
            return False, "Only WhatsApp messages accepted by Twilio can be checked."
        try:
            client, _ = self._twilio()
            m = client.messages(r["provider_id"]).fetch()
            self.db.x("UPDATE notification_logs SET status=?, error=? WHERE id=?",
                      (m.status, f"{m.error_code or ''} {m.error_message or ''}".strip(), log_id))
            return True, f"Twilio reports status: {m.status}"
        except Exception as e:  # noqa
            return False, f"Could not fetch status: {e}"

    def deliver(self, channel, recipient, subject, body, event_key=None):
        if channel == "Email":
            return self.send_email(recipient, subject, body, event_key)
        return self.send_whatsapp(recipient, body, subject, event_key)


# ----------------------------------------------------------------------------
# 7. GUI TOOLKIT  (theme, styled widgets, dialogs, charts)
# ----------------------------------------------------------------------------
T = dict(THEMES["dark"])          # the active palette; mutated in place when the theme changes
FONT = "Segoe UI"
F = {"base": (FONT, 10), "bold": (FONT, 10, "bold"), "small": (FONT, 9), "h1": (FONT, 18, "bold"),
     "h2": (FONT, 13, "bold"), "big": (FONT, 22, "bold"), "mono": ("Consolas", 10)}


def set_theme(name):
    T.clear()
    T.update(THEMES.get(name, THEMES["dark"]))


def apply_style(root):
    s = ttk.Style(root)
    s.theme_use("clam")
    s.configure(".", background=T["bg"], foreground=T["text"], font=F["base"], bordercolor=T["border"],
                focuscolor=T["card"])
    s.configure("Treeview", background=T["card"], fieldbackground=T["card"], foreground=T["text"], rowheight=28,
                borderwidth=0, font=F["base"])
    s.configure("Treeview.Heading", background=T["bg"], foreground=T["muted"], relief="flat", font=F["bold"],
                padding=(6, 6), borderwidth=0)
    s.map("Treeview", background=[("selected", T["select"])], foreground=[("selected", T["text"])])
    s.map("Treeview.Heading", background=[("active", T["hover"])])
    s.configure("TEntry", fieldbackground=T["input"], foreground=T["text"], insertcolor=T["text"],
                bordercolor=T["border"], lightcolor=T["border"], darkcolor=T["border"], padding=5)
    s.map("TEntry", bordercolor=[("focus", T["accent"])], lightcolor=[("focus", T["accent"])],
          darkcolor=[("focus", T["accent"])])
    s.configure("TCombobox", fieldbackground=T["input"], background=T["input"], foreground=T["text"],
                arrowcolor=T["muted"], bordercolor=T["border"], lightcolor=T["border"], darkcolor=T["border"],
                padding=4)
    s.map("TCombobox", fieldbackground=[("readonly", T["input"]), ("disabled", T["card"])],
          foreground=[("readonly", T["text"]), ("disabled", T["muted"])],
          selectbackground=[("readonly", T["input"])], selectforeground=[("readonly", T["text"])],
          background=[("active", T["hover"])])
    s.configure("TSpinbox", fieldbackground=T["input"], foreground=T["text"], arrowcolor=T["muted"],
                background=T["input"], bordercolor=T["border"], lightcolor=T["border"], darkcolor=T["border"])
    s.configure("TNotebook", background=T["bg"], borderwidth=0, tabmargins=(0, 0, 0, 0))
    s.configure("TNotebook.Tab", background=T["sidebar"], foreground=T["muted"], padding=(16, 8), borderwidth=0,
                font=F["bold"])
    s.map("TNotebook.Tab", background=[("selected", T["card"])], foreground=[("selected", T["accent"])])
    s.configure("TScrollbar", background=T["border"], troughcolor=T["bg"], arrowcolor=T["muted"], bordercolor=T["bg"],
                relief="flat", gripcount=0)
    s.map("TScrollbar", background=[("active", T["muted"])])
    for n in ("Card.TCheckbutton", "Card.TRadiobutton"):
        s.configure(n, background=T["card"], foreground=T["text"], indicatorcolor=T["input"],
                    indicatorbackground=T["input"])
        s.map(n, background=[("active", T["card"])], indicatorcolor=[("selected", T["accent"])],
              indicatorbackground=[("selected", T["accent"])])
    s.configure("Horizontal.TScale", background=T["card"], troughcolor=T["input"])
    s.configure("TProgressbar", troughcolor=T["input"], background=T["accent"], bordercolor=T["border"])
    root.option_add("*TCombobox*Listbox.background", T["input"])
    root.option_add("*TCombobox*Listbox.foreground", T["text"])
    root.option_add("*TCombobox*Listbox.selectBackground", T["accent"])
    root.option_add("*TCombobox*Listbox.selectForeground", T["on_accent"])
    root.option_add("*TCombobox*Listbox.font", F["base"])
    root.configure(bg=T["bg"])


def lbl(parent, text="", kind="base", bg=None, **kw):
    """kind: base | muted | h1 | h2 | big | small | bold | error | success | warning"""
    fg = {"muted": T["muted"], "small": T["muted"], "error": T["error"], "success": T["success"],
          "warning": T["warning"]}.get(kind, T["text"])
    font = {"h1": F["h1"], "h2": F["h2"], "big": F["big"], "small": F["small"], "bold": F["bold"]}.get(kind, F["base"])
    return tk.Label(parent, text=text, bg=bg or parent.cget("bg"), fg=fg, font=font, **kw)


class Btn(tk.Label):
    """Flat button with hover effect. kind: primary | secondary | danger | success | ghost"""

    def __init__(self, parent, text, command=None, kind="secondary", width=None, **kw):
        self.kind, self.command, self.enabled = kind, command, True
        super().__init__(parent, text=text, font=F["bold"], cursor="hand2", padx=14, pady=7, width=width or 0, **kw)
        self._paint(False)
        self.bind("<Enter>", lambda e: self._paint(True))
        self.bind("<Leave>", lambda e: self._paint(False))
        self.bind("<Button-1>", self._click)

    def _colors(self, hover):
        k = self.kind
        if not self.enabled:
            return T["border"], T["muted"]
        if k == "primary":
            return (T["accent2"] if hover else T["accent"]), T["on_accent"]
        if k == "danger":
            return (T["error"] if not hover else "#F87171"), "#FFFFFF"
        if k == "success":
            return (T["success"] if not hover else "#4ADE80"), "#FFFFFF" if T["on_accent"] != "#0F172A" else "#0F172A"
        if k == "ghost":
            return (T["hover"] if hover else self.master.cget("bg")), T["text"]
        return (T["hover"] if hover else T["input"]), T["text"]

    def _paint(self, hover):
        bg, fg = self._colors(hover)
        self.configure(bg=bg, fg=fg, cursor="hand2" if self.enabled else "arrow")

    def _click(self, _e):
        if self.enabled and self.command:
            self.command()

    def set_enabled(self, on):
        self.enabled = on
        self._paint(False)

    def set_text(self, text):
        self.configure(text=text)


class Card(tk.Frame):
    """Bordered panel on the card colour."""

    def __init__(self, parent, **kw):
        super().__init__(parent, bg=T["card"], highlightbackground=T["border"], highlightthickness=1, **kw)


class RoundedCard(tk.Canvas):
    """Canvas-drawn card with rounded corners. Put widgets in `.inner`. Give it a fixed height."""

    def __init__(self, parent, height=96, radius=14, **kw):
        super().__init__(parent, height=height, bg=parent.cget("bg"), highlightthickness=0, **kw)
        self.r = radius
        self.inner = tk.Frame(self, bg=T["card"])
        self.win = self.create_window(radius // 2 + 4, radius // 2 + 2, window=self.inner, anchor="nw")
        self.bind("<Configure>", self._draw)

    def _draw(self, e):
        self.delete("bg")
        w, h, r = e.width - 1, e.height - 1, self.r
        pts = [r, 0, w - r, 0, w, 0, w, r, w, h - r, w, h, w - r, h, r, h, 0, h, 0, h - r, 0, r, 0, 0]
        self.create_polygon(pts, smooth=True, fill=T["card"], outline=T["border"], tags="bg")
        self.tag_lower("bg")
        self.itemconfigure(self.win, width=max(10, e.width - r - 8), height=max(10, e.height - r - 4))


class ScrollFrame(tk.Frame):
    """A vertically scrollable area. Add children to `.body`."""

    def __init__(self, parent, **kw):
        super().__init__(parent, bg=T["bg"], **kw)
        self.canvas = tk.Canvas(self, bg=T["bg"], highlightthickness=0)
        sb = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.canvas.pack(side="left", fill="both", expand=True)
        self.body = tk.Frame(self.canvas, bg=T["bg"])
        self.win = self.canvas.create_window((0, 0), window=self.body, anchor="nw")
        self.body.bind("<Configure>", lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas.bind("<Configure>", lambda e: self.canvas.itemconfigure(self.win, width=e.width))
        for w in (self.canvas, self.body):
            w.bind("<Enter>", self._bind_wheel)
            w.bind("<Leave>", self._unbind_wheel)

    def _bind_wheel(self, _e):
        self.canvas.bind_all("<MouseWheel>", self._wheel)
        self.canvas.bind_all("<Button-4>", self._wheel)
        self.canvas.bind_all("<Button-5>", self._wheel)

    def _unbind_wheel(self, _e):
        for ev in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            self.canvas.unbind_all(ev)

    def _wheel(self, e):
        if self.body.winfo_height() <= self.canvas.winfo_height():
            return
        d = -1 if (getattr(e, "num", 0) == 4 or getattr(e, "delta", 0) > 0) else 1
        self.canvas.yview_scroll(d * 2, "units")


class Table(tk.Frame):
    """Treeview with scrollbars, click-to-sort headers and row tags."""

    def __init__(self, parent, columns, height=10, on_select=None, on_double=None, **kw):
        super().__init__(parent, bg=T["card"], **kw)
        self.cols = [c[0] for c in columns]
        self.tree = ttk.Treeview(self, columns=self.cols, show="headings", height=height, selectmode="browse")
        for key, title, width, *anchor in columns:
            self.tree.heading(key, text=title, command=lambda k=key: self.sort_by(k))
            self.tree.column(key, width=width, minwidth=40, anchor=(anchor[0] if anchor else "w"))
        ys = ttk.Scrollbar(self, orient="vertical", command=self.tree.yview)
        xs = ttk.Scrollbar(self, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        ys.grid(row=0, column=1, sticky="ns")
        xs.grid(row=1, column=0, sticky="ew")
        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(0, weight=1)
        self.tree.tag_configure("late", foreground=T["warning"])
        self.tree.tag_configure("bad", foreground=T["error"])
        self.tree.tag_configure("good", foreground=T["success"])
        self.tree.tag_configure("muted", foreground=T["muted"])
        self._rev = {}
        if on_select:
            self.tree.bind("<<TreeviewSelect>>", lambda e: on_select())
        if on_double:
            self.tree.bind("<Double-1>", lambda e: on_double())

    def fill(self, rows, iids=None, tags=None):
        self.tree.delete(*self.tree.get_children())
        for i, r in enumerate(rows):
            self.tree.insert("", "end", iid=str(iids[i]) if iids else None, values=list(r),
                             tags=(tags[i],) if tags and tags[i] else ())

    def selected(self):
        s = self.tree.selection()
        return s[0] if s else None

    def row(self, iid):
        return self.tree.item(iid, "values") if iid else None

    def insert_top(self, values, tag=None, limit=100):
        self.tree.insert("", 0, values=list(values), tags=(tag,) if tag else ())
        for extra in self.tree.get_children()[limit:]:
            self.tree.delete(extra)

    def sort_by(self, key):
        items = [(self.tree.set(i, key), i) for i in self.tree.get_children()]

        def k(v):
            s = v[0].replace("%", "").strip()
            try:
                return (0, float(s))
            except ValueError:
                return (1, s.lower())
        rev = self._rev.get(key, False)
        items.sort(key=k, reverse=rev)
        self._rev[key] = not rev
        for pos, (_, i) in enumerate(items):
            self.tree.move(i, "", pos)


class IdCombo(ttk.Combobox):
    """Read-only combobox that maps visible labels to ids."""

    def __init__(self, parent, width=24, **kw):
        super().__init__(parent, state="readonly", width=width, **kw)
        self.ids = []

    def set_items(self, items, none_label=None, keep=True):
        old = self.get_id()
        items = list(items)
        if none_label is not None:
            items = [(None, none_label)] + items
        self.ids = [i for i, _ in items]
        self["values"] = [l for _, l in items]
        if keep and old in self.ids:
            self.set_id(old)
        elif self.ids:
            self.current(0)
        else:
            self.set("")

    def get_id(self):
        i = self.current()
        return self.ids[i] if 0 <= i < len(self.ids) else None

    def set_id(self, id_):
        if id_ in self.ids:
            self.current(self.ids.index(id_))
        elif self.ids:
            self.current(0)


def field_row(parent, label, widget_factory, row, col=0, colspan=1, bg=None):
    """Label above a widget, placed on a grid. Returns the widget."""
    f = tk.Frame(parent, bg=bg or parent.cget("bg"))
    f.grid(row=row, column=col, columnspan=colspan, sticky="ew", padx=6, pady=4)
    lbl(f, label, "small").pack(anchor="w")
    w = widget_factory(f)
    w.pack(fill="x", pady=(2, 0))
    return w


def entry(parent, var=None, width=24, show=None):
    return ttk.Entry(parent, textvariable=var, width=width, show=show or "")


def text_box(parent, height=8, width=50, readonly=True):
    t = tk.Text(parent, height=height, width=width, bg=T["input"], fg=T["text"], insertbackground=T["text"],
                relief="flat", highlightthickness=1, highlightbackground=T["border"], font=F["mono"], wrap="word",
                padx=8, pady=6)
    if readonly:
        t.configure(state="disabled")
    return t


def set_text(widget, content):
    widget.configure(state="normal")
    widget.delete("1.0", "end")
    widget.insert("1.0", content)
    widget.configure(state="disabled")


class ChartPanel(tk.Frame):
    """Matplotlib figure embedded in Tk, coloured from the active theme."""

    def __init__(self, parent, figsize=(5, 3), **kw):
        super().__init__(parent, bg=T["card"], **kw)
        if Figure is None:
            lbl(self, "Matplotlib is not installed.\npip install matplotlib", "error").pack(expand=True)
            self.fig = self.canvas = None
            return
        self.fig = Figure(figsize=figsize, dpi=100, facecolor=T["card"])
        self.canvas = FigureCanvasTkAgg(self.fig, master=self)
        self.canvas.get_tk_widget().configure(bg=T["card"], highlightthickness=0)
        self.canvas.get_tk_widget().pack(fill="both", expand=True)

    def axes(self):
        self.fig.clear()
        ax = self.fig.add_subplot(111)
        ax.set_facecolor(T["card"])
        ax.tick_params(colors=T["muted"], labelsize=8)
        for sp in ax.spines.values():
            sp.set_color(T["border"])
        ax.xaxis.label.set_color(T["muted"])
        ax.yaxis.label.set_color(T["muted"])
        ax.title.set_color(T["text"])
        return ax

    def empty(self, message="No data for this selection yet."):
        ax = self.axes()
        ax.axis("off")
        ax.text(0.5, 0.5, message, ha="center", va="center", color=T["muted"], fontsize=10, transform=ax.transAxes)
        self.draw()

    def draw(self):
        if self.canvas is None:
            return
        try:
            self.fig.tight_layout(pad=1.2)
        except Exception:  # noqa
            pass
        self.canvas.draw_idle()


_FONT_CACHE = {}


def pil_font(size=14):
    if size in _FONT_CACHE:
        return _FONT_CACHE[size]
    from PIL import ImageFont
    font = None
    for name in ("segoeui.ttf", "arial.ttf", "DejaVuSans.ttf", "Helvetica.ttc", "LiberationSans-Regular.ttf"):
        try:
            font = ImageFont.truetype(name, size)
            break
        except OSError:
            continue
    _FONT_CACHE[size] = font or ImageFont.load_default()
    return _FONT_CACHE[size]


def render_frame(frame, results, box_w, box_h, min_ok=True):
    """BGR frame + face results -> Tk PhotoImage fitted into box_w x box_h with boxes and labels drawn on it."""
    from PIL import ImageDraw
    h, w = frame.shape[:2]
    scale = max(0.1, min(box_w / w, box_h / h))
    nw, nh = int(w * scale), int(h * scale)
    img = Image.fromarray(cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)).resize((nw, nh), Image.BILINEAR)
    d = ImageDraw.Draw(img)
    font = pil_font(14)
    for r in results:
        x, y, bw, bh = [v * scale for v in r["box"]]
        if not r["ok"]:
            col, text = T["warning"], r["msg"]
        elif r["pid"]:
            col, text = T["success"], f'{r["name"]}  {r["score"]:.2f}'
        else:
            col, text = T["error"], "Unknown" + (f'  {r["score"]:.2f}' if r["score"] else "")
        if r["ok"] and not r.get("moving", True):
            col, text = T["warning"], text + "  (no motion)"
        d.rectangle([x, y, x + bw, y + bh], outline=col, width=3)
        tw = d.textlength(text, font=font)
        ty = y - 22 if y > 24 else y + bh + 2
        d.rectangle([x, ty, x + tw + 10, ty + 20], fill=col)
        d.text((x + 5, ty + 2), text, fill="#000000" if col in (T["warning"], T["success"]) else "#FFFFFF", font=font)
    return ImageTk.PhotoImage(img)


# ----------------------------------------------------------------------------
# Generic modal form dialog
# ----------------------------------------------------------------------------
def ask_form(app, title, fields, initial=None, validate=None, ok_text="Save", width=44):
    """fields: list of dicts {key,label,kind,values}.
       kind: entry | combo (editable, values=[str]) | choice (read-only, values=[(id,label)]) | text
       Returns a dict of values, or None when cancelled. `validate(values)` returns an error string or None."""
    initial = initial or {}
    dlg = tk.Toplevel(app)
    dlg.title(title)
    dlg.configure(bg=T["card"])
    dlg.transient(app)
    dlg.resizable(False, False)
    body = tk.Frame(dlg, bg=T["card"], padx=18, pady=14)
    body.pack(fill="both", expand=True)
    lbl(body, title, "h2", bg=T["card"]).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 8))
    widgets, out = {}, {"v": None}
    for i, f in enumerate(fields, start=1):
        k, kind = f["key"], f.get("kind", "entry")
        wrap = tk.Frame(body, bg=T["card"])
        wrap.grid(row=i, column=0, columnspan=2, sticky="ew", pady=3)
        lbl(wrap, f["label"], "small", bg=T["card"]).pack(anchor="w")
        if kind == "choice":
            w = IdCombo(wrap, width=width)
            w.set_items(f["values"])
            w.set_id(initial.get(k))
        elif kind == "combo":
            w = ttk.Combobox(wrap, values=f.get("values", []), width=width)
            w.set(initial.get(k, "") or "")
        elif kind == "text":
            w = text_box(wrap, height=4, width=width, readonly=False)
            w.insert("1.0", initial.get(k, "") or "")
        else:
            w = ttk.Entry(wrap, width=width + 2, show=f.get("show", ""))
            w.insert(0, "" if initial.get(k) is None else str(initial.get(k)))
            if f.get("readonly"):
                w.configure(state="readonly")
        w.pack(fill="x", pady=(2, 0))
        widgets[k] = (kind, w)
    err = lbl(body, "", "error", bg=T["card"], wraplength=380, justify="left")
    err.grid(row=len(fields) + 1, column=0, columnspan=2, sticky="w", pady=(6, 0))

    def collect():
        vals = {}
        for k, (kind, w) in widgets.items():
            vals[k] = (w.get_id() if kind == "choice" else w.get("1.0", "end").strip() if kind == "text"
                       else w.get().strip())
        return vals

    def ok():
        vals = collect()
        msg = validate(vals) if validate else None
        if msg:
            err.configure(text=msg)
            return
        out["v"] = vals
        dlg.destroy()

    btns = tk.Frame(body, bg=T["card"])
    btns.grid(row=len(fields) + 2, column=0, columnspan=2, sticky="e", pady=(12, 0))
    Btn(btns, "Cancel", dlg.destroy, "secondary").pack(side="right", padx=(8, 0))
    Btn(btns, ok_text, ok, "primary").pack(side="right")
    dlg.bind("<Escape>", lambda e: dlg.destroy())
    dlg.update_idletasks()
    dlg.geometry(f"+{app.winfo_rootx() + 120}+{app.winfo_rooty() + 60}")
    dlg.grab_set()
    first = next(iter(widgets.values()))[1]
    first.focus_set()
    app.wait_window(dlg)
    return out["v"]


def show_table_dialog(app, title, columns, rows, width=760, height=420, tags=None):
    dlg = tk.Toplevel(app)
    dlg.title(title)
    dlg.configure(bg=T["card"])
    dlg.transient(app)
    dlg.geometry(f"{width}x{height}+{app.winfo_rootx() + 100}+{app.winfo_rooty() + 60}")
    lbl(dlg, title, "h2", bg=T["card"]).pack(anchor="w", padx=16, pady=(14, 6))
    t = Table(dlg, columns, height=12)
    t.pack(fill="both", expand=True, padx=16, pady=(0, 8))
    t.fill(rows, tags=tags)
    Btn(dlg, "Close", dlg.destroy, "secondary").pack(anchor="e", padx=16, pady=(0, 14))
    dlg.bind("<Escape>", lambda e: dlg.destroy())
    return dlg


def show_info_dialog(app, title, lines):
    """lines: list of (label, value)."""
    dlg = tk.Toplevel(app)
    dlg.title(title)
    dlg.configure(bg=T["card"])
    dlg.transient(app)
    dlg.resizable(False, False)
    body = tk.Frame(dlg, bg=T["card"], padx=20, pady=16)
    body.pack()
    lbl(body, title, "h2", bg=T["card"]).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 10))
    for i, (k, v) in enumerate(lines, start=1):
        lbl(body, k, "muted", bg=T["card"]).grid(row=i, column=0, sticky="nw", padx=(0, 16), pady=2)
        lbl(body, str(v) if v not in (None, "") else "-", bg=T["card"], wraplength=360, justify="left").grid(
            row=i, column=1, sticky="w", pady=2)
    Btn(body, "Close", dlg.destroy, "secondary").grid(row=len(lines) + 1, column=1, sticky="e", pady=(14, 0))
    dlg.bind("<Escape>", lambda e: dlg.destroy())
    dlg.geometry(f"+{app.winfo_rootx() + 140}+{app.winfo_rooty() + 80}")
    return dlg


class Page(tk.Frame):
    """Base class: every page is built once, then refreshed by on_show() each time it is opened."""
    title = ""

    def __init__(self, app, parent):
        super().__init__(parent, bg=T["bg"])
        self.app, self.db = app, app.db
        self.build()

    def build(self):
        pass

    def on_show(self):
        pass

    def on_hide(self):
        pass

    def section(self, parent, title=None, **grid):
        c = Card(parent)
        if grid:
            c.grid(**grid)
        if title:
            lbl(c, title, "h2", bg=T["card"]).pack(anchor="w", padx=14, pady=(12, 4))
        return c

    def toolbar(self, parent):
        f = tk.Frame(parent, bg=T["card"])
        f.pack(fill="x", padx=12, pady=8)
        return f


# ----------------------------------------------------------------------------
# 8. PAGES
# ----------------------------------------------------------------------------
class DashboardPage(Page):
    title = "Dashboard"

    def build(self):
        self.after_id = None
        sf = ScrollFrame(self)
        sf.pack(fill="both", expand=True)
        b = sf.body
        b.grid_columnconfigure(0, weight=1)
        grid = tk.Frame(b, bg=T["bg"])
        grid.grid(row=0, column=0, sticky="ew", padx=14, pady=(14, 4))
        self.stat = {}
        spec = [("people", "Registered people", T["accent"]), ("marked", "Attendance marked today", T["success"]),
                ("pct", "Today's attendance", T["accent2"]), ("records", "Total attendance records", T["text"]),
                ("unknown", "Unknown face events today", T["warning"]), ("classes", "Total classes", T["text"]),
                ("sessions", "Attendance sessions held", T["text"]), ("next", "Upcoming class", T["accent"])]
        for i, (k, title, color) in enumerate(spec):
            card = RoundedCard(grid, height=104)
            card.grid(row=i // 4, column=i % 4, sticky="ew", padx=6, pady=6)
            grid.grid_columnconfigure(i % 4, weight=1, uniform="stat")
            lbl(card.inner, title, "small", bg=T["card"]).pack(anchor="w")
            v = lbl(card.inner, "-", "h2" if k == "next" else "big", bg=T["card"])
            v.configure(fg=color)
            v.pack(anchor="w", pady=(2, 0))
            sub = lbl(card.inner, "", "small", bg=T["card"])
            sub.pack(anchor="w")
            self.stat[k] = (v, sub)

        mid = tk.Frame(b, bg=T["bg"])
        mid.grid(row=1, column=0, sticky="ew", padx=14, pady=4)
        mid.grid_columnconfigure(0, weight=3, uniform="m")
        mid.grid_columnconfigure(1, weight=2, uniform="m")
        left = self.section(mid, "Recent attendance", row=0, column=0, sticky="nsew", padx=6)
        self.recent = Table(left, [("time", "Time", 130), ("id", "ID", 70), ("name", "Name", 140),
                                   ("cls", "Class", 110), ("status", "Status", 70), ("out", "Out", 70)], height=9)
        self.recent.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        right = self.section(mid, "Today's summary", row=0, column=1, sticky="nsew", padx=6)
        self.sum_labels = {}
        for k, text, col in [("on_time", "On time", T["success"]), ("late", "Late", T["warning"]),
                             ("checked_out", "Checked out", T["accent2"]), ("absent", "Confirmed absent", T["error"]),
                             ("nodata", "Scheduled, attendance not taken", T["muted"])]:
            row = tk.Frame(right, bg=T["card"])
            row.pack(fill="x", padx=14, pady=2)
            lbl(row, text, bg=T["card"]).pack(side="left")
            v = lbl(row, "0", "bold", bg=T["card"])
            v.configure(fg=col)
            v.pack(side="right")
            self.sum_labels[k] = v
        tk.Frame(right, bg=T["border"], height=1).pack(fill="x", padx=14, pady=8)
        self.status_labels = {}
        for k, text in [("camera", "Camera"), ("db", "Database"), ("models", "Face models")]:
            row = tk.Frame(right, bg=T["card"])
            row.pack(fill="x", padx=14, pady=2)
            lbl(row, text, "muted", bg=T["card"]).pack(side="left")
            v = lbl(row, "-", bg=T["card"], anchor="e", wraplength=240, justify="right")
            v.pack(side="right")
            self.status_labels[k] = v
        Btn(right, "Test camera", self.test_camera, "secondary").pack(anchor="w", padx=14, pady=(8, 12))

        charts = tk.Frame(b, bg=T["bg"])
        charts.grid(row=2, column=0, sticky="ew", padx=14, pady=4)
        charts.grid_columnconfigure((0, 1), weight=1, uniform="c")
        self.trend = self._chart(charts, "Weekly attendance trend (people present per day)", 0)
        self.over = self._chart(charts, "Attendance status overview (today, scheduled classes)", 1)

        qa = self.section(b, "Quick actions", row=3, column=0, sticky="ew", padx=20, pady=(4, 20))
        row = tk.Frame(qa, bg=T["card"])
        row.pack(fill="x", padx=12, pady=(2, 14))
        for text, kind, fn in [("Start Attendance", "primary", lambda: self.app.show_page("live")),
                               ("Enroll Person", "secondary", lambda: self.app.show_page("enroll")),
                               ("View Records", "secondary", lambda: self.app.show_page("records")),
                               ("Open Timetable", "secondary", lambda: self.app.show_page("classes", tab=1)),
                               ("Generate Monthly Report", "secondary", lambda: self.app.show_page("monthly"))]:
            Btn(row, text, fn, kind).pack(side="left", padx=4)

    def _chart(self, parent, title, col):
        c = self.section(parent, title, row=0, column=col, sticky="nsew", padx=6)
        p = ChartPanel(c, figsize=(4.5, 2.6))
        p.configure(height=230)
        p.pack_propagate(False)
        p.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        return p

    def test_camera(self):
        idx = safe_int(self.db.get("camera_index"), 0)
        self.status_labels["camera"].configure(text="Testing...", fg=T["muted"])

        def work():
            cap = cv2.VideoCapture(idx, cv2.CAP_DSHOW) if os.name == "nt" else cv2.VideoCapture(idx)
            try:
                if not cap.isOpened():
                    return False
                ok, _ = cap.read()
                return ok
            finally:
                cap.release()

        def done(ok, err):
            self.app.camera_status = f"Camera {idx} OK" if (ok and not err) else f"Camera {idx} not available"
            if not ok:
                self.db.alert("Camera error", f"Camera test failed for index {idx}")
            self.refresh()
        self.app.run_bg(work, done)

    def refresh(self):
        try:
            d = self.app.rep.dashboard()
        except Exception as e:  # noqa
            log_exc("dashboard")
            self.db.alert("Database error", "Dashboard query failed", str(e))
            self.app.toast("Could not load dashboard statistics.", "error")
            return
        S = self.stat
        S["people"][0].configure(text=d["people"]); S["people"][1].configure(text="enrolled faces")
        S["marked"][0].configure(text=d["marked"]); S["marked"][1].configure(text="unique people today")
        S["pct"][0].configure(text=d["pct_txt"]); S["pct"][1].configure(text=d["pct_sub"])
        S["records"][0].configure(text=d["records"]); S["records"][1].configure(text="all time")
        S["unknown"][0].configure(text=d["unknown"]); S["unknown"][1].configure(text="logged in Alerts")
        S["classes"][0].configure(text=d["classes"]); S["classes"][1].configure(text="defined")
        S["sessions"][0].configure(text=d["sessions"]); S["sessions"][1].configure(text="class/session/day")
        r, dt = d["next_class"]
        if r:
            S["next"][0].configure(text=r["class_name"][:22])
            S["next"][1].configure(text=f"{DAYS[r['day_of_week']][:3]} {dt:%d %b}, {r['start_time']}-{r['end_time']}")
        else:
            S["next"][0].configure(text="None")
            S["next"][1].configure(text="Add entries in Timetable")
        for k, v in self.sum_labels.items():
            v.configure(text=d[k])
        rows = self.db.q("""SELECT check_in, person_id, person_name, class_name, status, check_out FROM attendance_records
                            ORDER BY check_in DESC LIMIT 12""")
        self.recent.fill([(r[0], r[1], r[2], r[3] or "-", r[4], (r[5] or "")[11:16]) for r in rows],
                         tags=["late" if r[4] == "Late" else None for r in rows])
        ok, txt = self.db.status()
        self.status_labels["db"].configure(text=("OK - " if ok else "PROBLEM - ") + txt, fg=T["success"] if ok else T["error"])
        eng = self.app.engine
        self.status_labels["models"].configure(text="Ready" if eng.ready else eng.error[:60],
                                               fg=T["success"] if eng.ready else T["error"])
        cs = self.app.camera_status
        self.status_labels["camera"].configure(text=cs, fg=T["error"] if "not" in cs or "error" in cs.lower()
                                               else T["success"] if "OK" in cs or "Running" in cs else T["muted"])
        self._draw_charts(d)

    def _draw_charts(self, d):
        if Figure is None:
            return
        ax = self.trend.axes()
        labels, vals = [t[0] for t in d["trend"]], [t[1] for t in d["trend"]]
        if sum(vals) == 0:
            self.trend.empty("No attendance recorded in the last 7 days.")
        else:
            ax.bar(labels, vals, color=T["accent"], width=0.6)
            ax.set_ylabel("People")
            ax.yaxis.get_major_locator().set_params(integer=True)
            for i, v in enumerate(vals):
                ax.text(i, v, str(v), ha="center", va="bottom", color=T["muted"], fontsize=8)
            self.trend.draw()
        ax = self.over.axes()
        parts = [("On time", d["on_time"], T["success"]), ("Late", d["late"], T["warning"]),
                 ("Absent", d["absent"], T["error"]), ("No data", d["nodata"], T["muted"])]
        parts = [p for p in parts if p[1] > 0]
        if not parts:
            self.over.empty("Nothing scheduled or recorded yet today.")
        else:
            ax.pie([p[1] for p in parts], labels=[f"{p[0]} ({p[1]})" for p in parts], colors=[p[2] for p in parts],
                   textprops={"color": T["text"], "fontsize": 8}, wedgeprops={"width": 0.45, "edgecolor": T["card"]})
            self.over.draw()

    def on_show(self):
        self.refresh()
        self._loop()

    def _loop(self):
        self.after_cancel_safe()
        self.after_id = self.after(30000, lambda: (self.refresh(), self._loop()))

    def after_cancel_safe(self):
        if self.after_id:
            try:
                self.after_cancel(self.after_id)
            except tk.TclError:
                pass
            self.after_id = None

    def on_hide(self):
        self.after_cancel_safe()


# ----------------------------------------------------------------------------
class LivePage(Page):
    title = "Live Attendance"

    def build(self):
        self.cam, self.after_id, self.paused, self.photo = None, None, False, None
        self.tracker, self.slot_id, self.last_seq = MotionTracker(), 0, -1
        self.stable, self.last_event, self.last_unknown = {}, {}, 0.0
        self.pending, self.cur_pending = deque(), None
        self.defaults_applied = False
        self.grid_columnconfigure(0, weight=3)
        self.grid_columnconfigure(1, weight=1, minsize=330)
        self.grid_rowconfigure(0, weight=1)

        left = Card(self)
        left.grid(row=0, column=0, sticky="nsew", padx=(14, 7), pady=14)
        bar = tk.Frame(left, bg=T["card"])
        bar.pack(fill="x", padx=12, pady=10)
        self.b_start = Btn(bar, "Start camera", self.start, "primary")
        self.b_stop = Btn(bar, "Stop camera", self.stop, "danger")
        self.b_pause = Btn(bar, "Pause attendance", self.pause, "secondary")
        self.b_resume = Btn(bar, "Resume attendance", self.resume, "success")
        for b in (self.b_start, self.b_stop, self.b_pause, self.b_resume):
            b.pack(side="left", padx=(0, 6))
        self.cam_info = lbl(bar, "Camera stopped", "muted", bg=T["card"])
        self.cam_info.pack(side="right")
        holder = tk.Frame(left, bg="#000000")
        holder.pack(fill="both", expand=True, padx=12)
        holder.pack_propagate(False)
        self.holder = holder
        self.video = tk.Label(holder, bg="#000000", fg="#94A3B8", text="Camera is off\nPress 'Start camera'",
                              font=F["h2"])
        self.video.pack(fill="both", expand=True)
        self.confirm = tk.Frame(left, bg=T["warning"])
        self.confirm_lbl = tk.Label(self.confirm, text="", bg=T["warning"], fg="#000000", font=F["bold"])
        self.confirm_lbl.pack(side="left", padx=10, pady=6)
        Btn(self.confirm, "Skip", self.skip_pending, "secondary").pack(side="right", padx=6, pady=4)
        Btn(self.confirm, "Confirm attendance", self.confirm_pending, "success").pack(side="right", pady=4)
        panel = self.panel = tk.Frame(left, bg=T["card"])
        panel.pack(fill="x", padx=12, pady=10)
        self.r_name = lbl(panel, "-", "h2", bg=T["card"])
        self.r_name.pack(anchor="w")
        self.r_info = lbl(panel, "ID: -    Similarity: -", "muted", bg=T["card"])
        self.r_info.pack(anchor="w")
        self.r_status = lbl(panel, "Recognition status: waiting for camera", bg=T["card"])
        self.r_status.pack(anchor="w")
        self.warn = lbl(panel, "", "warning", bg=T["card"])
        self.warn.pack(anchor="w")

        sf = ScrollFrame(self)
        sf.grid(row=0, column=1, sticky="nsew", padx=(7, 14), pady=14)
        rc = Card(sf.body)
        rc.pack(fill="x")
        lbl(rc, "Session setup", "h2", bg=T["card"]).pack(anchor="w", padx=14, pady=(12, 2))
        form = tk.Frame(rc, bg=T["card"])
        form.pack(fill="x", padx=8, pady=(0, 8))
        form.grid_columnconfigure(0, weight=1)
        camrow = tk.Frame(form, bg=T["card"])
        camrow.grid(row=0, column=0, sticky="ew", padx=6, pady=4)
        lbl(camrow, "Camera index", "small", bg=T["card"]).pack(anchor="w")
        inner = tk.Frame(camrow, bg=T["card"])
        inner.pack(fill="x")
        self.cam_c = ttk.Combobox(inner, values=["0", "1", "2", "3", "4"], state="readonly", width=6)
        self.cam_c.pack(side="left")
        Btn(inner, "Scan cameras", self.scan, "secondary").pack(side="left", padx=6)
        self.res_c = field_row(form, "Resolution", lambda p: ttk.Combobox(p, values=RESOLUTIONS, state="readonly"), 1, bg=T["card"])
        self.class_c = field_row(form, "Class", lambda p: IdCombo(p), 2, bg=T["card"])
        self.sess_c = field_row(form, "Session", lambda p: IdCombo(p), 3, bg=T["card"])
        self.loc_c = field_row(form, "Location", lambda p: IdCombo(p), 4, bg=T["card"])
        self.action_c = field_row(form, "Action", lambda p: ttk.Combobox(p, values=["Check-in", "Check-out"], state="readonly"), 5, bg=T["card"])
        self.mode_c = field_row(form, "Attendance mode", lambda p: ttk.Combobox(
            p, values=["Automatic attendance", "Manual confirmation"], state="readonly"), 6, bg=T["card"])
        self.action_c.set("Check-in")
        self.class_c.bind("<<ComboboxSelected>>", lambda e: self.class_changed())
        self.sched = lbl(rc, "", "small", bg=T["card"], wraplength=290, justify="left")
        self.sched.pack(anchor="w", padx=14, pady=(0, 12))

        ec = Card(sf.body)
        ec.pack(fill="both", expand=True, pady=(12, 0))
        lbl(ec, "This session", "h2", bg=T["card"]).pack(anchor="w", padx=14, pady=(12, 0))
        self.count = lbl(ec, "Marked: 0", "big", bg=T["card"])
        self.count.configure(fg=T["accent"])
        self.count.pack(anchor="w", padx=14)
        lbl(ec, "Recent recognition events", "small", bg=T["card"]).pack(anchor="w", padx=14, pady=(6, 2))
        self.events = Table(ec, [("t", "Time", 62), ("p", "Person", 110), ("e", "Result", 120), ("s", "Score", 48)],
                            height=9)
        self.events.pack(fill="both", expand=True, padx=8, pady=(0, 10))
        self.set_buttons()

    # -- setup helpers ----------------------------------------------------------------------
    def set_buttons(self):
        run = self.cam is not None
        self.b_start.set_enabled(not run)
        self.b_stop.set_enabled(run)
        self.b_pause.set_enabled(run and not self.paused)
        self.b_resume.set_enabled(run and self.paused)

    def refresh_lists(self):
        db = self.db
        self.class_c.set_items([(r["id"], f'{r["code"]} - {r["name"]}') for r in db.list_classes()], "(no class)")
        self.sess_c.set_items([(r["id"], r["name"]) for r in db.list_named("sessions")], "(no session)")
        self.loc_c.set_items([(r["id"], r["name"]) for r in db.list_named("locations")], "(no location)")

    def apply_defaults(self):
        db = self.db
        self.cam_c.set(db.get("camera_index"))
        self.res_c.set(db.get("camera_res"))
        self.class_c.set_id(safe_int(db.get("default_class"), 0) or None)
        self.sess_c.set_id(safe_int(db.get("default_session"), 0) or None)
        self.loc_c.set_id(safe_int(db.get("default_location"), 0) or None)
        self.mode_c.set("Manual confirmation" if db.get("attendance_mode") == "manual" else "Automatic attendance")
        self.class_changed()
        self.defaults_applied = True

    def class_changed(self):
        self.slot_id = 0
        cid = self.class_c.get_id()
        if not cid:
            self.sched.configure(text="No class selected: attendance is recorded without a schedule, so late "
                                      "status is not evaluated.")
            return
        r = self.app.att.find_slot(cid)
        self.sched.configure(text=(f"Timetable slot detected: {DAYS[r['day_of_week']][:3]} {r['start_time']}-"
                                   f"{r['end_time']} ({r['room_eff'] or 'no room'}). Late after {self.app.att.grace()} min."
                                   if r else "No timetable slot is running for this class right now, so late "
                                             "status is not evaluated."))

    def apply_slot(self, row):
        """Called by the timetable: pre-select class, session, location and the scheduled time."""
        self.refresh_lists()
        self.class_c.set_id(row["class_id"])
        self.sess_c.set_id(row["session_id"] or safe_int(self.db.get("default_session"), 0) or None)
        self.loc_c.set_id(row["location_id"] or safe_int(self.db.get("default_location"), 0) or None)
        self.slot_id = row["id"]
        self.sched.configure(text=f"Started from timetable: {DAYS[row['day_of_week']]} {row['start_time']}-"
                                  f"{row['end_time']}, {row['class_name']}, room {row['room_eff'] or '-'}. "
                                  f"Late after {self.app.att.grace()} min.")
        self.defaults_applied = True
        self.update_count()

    def ctx(self):
        cid, sid, lid, slot = (self.class_c.get_id() or 0, self.sess_c.get_id() or 0, self.loc_c.get_id() or 0,
                               self.slot_id)
        if not slot and cid:
            r = self.app.att.find_slot(cid)
            if r:
                slot, sid, lid = r["id"], sid or (r["session_id"] or 0), lid or (r["location_id"] or 0)
        return self.app.att.context(cid, sid, lid, slot)

    def update_count(self):
        self.count.configure(text=f"Marked: {self.app.att.today_count(self.ctx())}")

    def scan(self):
        self.app.toast("Scanning cameras...", "info")
        self.app.run_bg(probe_cameras, self._scan_done)

    def _scan_done(self, found, err):
        if err or not found:
            self.app.warn("No cameras were found. Check that a webcam is connected and not used by another app.")
            return
        self.cam_c["values"] = [str(i) for i in found]
        self.app.toast(f"Cameras found: {', '.join(map(str, found))}", "success")

    # -- camera lifecycle ------------------------------------------------------------------------
    def start(self):
        if self.cam:
            return
        if not self.app.require_models():
            return
        idx, res = safe_int(self.cam_c.get(), 0), self.res_c.get() or "640x480"
        self.tracker = MotionTracker()
        motion = self.db.get("motion_check") == "1"
        eng, tracker = self.app.engine, self.tracker
        self.cam = CameraThread(idx, res, lambda f: eng.analyse(f, True, tracker if motion else None))
        self.cam.start()
        self.paused, self.last_seq = False, -1
        self.stable.clear()
        self.cam_info.configure(text="Starting camera...")
        self.app.camera_status = f"Running (camera {idx})"
        self.set_buttons()
        self.after_id = self.after(40, self._tick)

    def stop(self):
        if self.after_id:
            try:
                self.after_cancel(self.after_id)
            except tk.TclError:
                pass
            self.after_id = None
        if self.cam:
            self.cam.stop()
            self.cam = None
            self.app.camera_status = "Stopped"
        self.pending.clear()
        self.cur_pending = None
        self.confirm.pack_forget()
        self.paused = False
        try:
            self.video.configure(image="", text="Camera is off\nPress 'Start camera'")
            self.video.image = None
            self.cam_info.configure(text="Camera stopped")
            self.warn.configure(text="")
            self.set_buttons()
        except tk.TclError:
            pass

    def pause(self):
        self.paused = True
        self.set_buttons()
        self.r_status.configure(text="Recognition status: PAUSED - nothing will be marked")

    def resume(self):
        self.paused = False
        self.set_buttons()

    def _tick(self):
        self.after_id = None
        if not self.cam:
            return
        cam = self.cam
        if cam.error and not cam.is_alive():
            msg = cam.error
            self.stop()
            self.app.camera_status = "Camera error"
            self.db.alert("Camera error", msg)
            self.app.warn(msg)
            return
        frame, results, seq = cam.latest()
        if frame is not None and seq != self.last_seq:
            self.last_seq = seq
            bw, bh = max(self.holder.winfo_width(), 320), max(self.holder.winfo_height(), 240)
            self.photo = render_frame(frame, results, bw, bh)
            self.video.configure(image=self.photo, text="")
            self.video.image = self.photo
            self.cam_info.configure(text=f"{cam.fps:.0f} fps   {len(results)} face(s)")
            self.process(results)
        self.after_id = self.after(30, self._tick)

    # -- recognition handling ------------------------------------------------------------------------
    def process(self, results):
        now = time.time()
        need = safe_int(self.db.get("stable_frames"), 3)
        cool = safe_int(self.db.get("cooldown_sec"), 10)
        motion = self.db.get("motion_check") == "1"
        if not results:
            self.stable.clear()
            self.r_status.configure(text="Recognition status: no face in view")
            self.warn.configure(text="")
            return
        best = max(results, key=lambda r: r["score"] if r["pid"] else -1)
        seen = set()
        unknown_seen = False
        for r in results:
            if not r["ok"]:
                continue
            if motion and not r["moving"]:
                continue
            key = r["pid"] or "?unknown"
            seen.add(key)
            self.stable[key] = self.stable.get(key, 0) + 1
            if self.stable[key] < need or self.paused:
                continue
            if r["pid"]:
                if now - self.last_event.get(r["pid"], 0) < cool:
                    continue
                if self.mode_c.get() == "Automatic attendance":
                    self.commit(r["pid"], r["name"], r["score"], "Auto")
                else:
                    self.queue_pending(r)
            else:
                unknown_seen = True
        for k in list(self.stable):
            if k not in seen:
                del self.stable[k]
        if unknown_seen and now - self.last_unknown > 15:
            self.last_unknown = now
            self.db.alert("Unknown face", "An unrecognised face was detected during live attendance",
                          f"Best similarity {best['score']:.2f}" if best["score"] else "")
        # Status panel
        if best["pid"] and best["ok"]:
            self.r_name.configure(text=best["name"], fg=T["success"])
            self.r_info.configure(text=f"ID: {best['pid']}    Similarity: {best['score']:.3f}")
            self.r_status.configure(text="Recognition status: recognised" + (" (paused)" if self.paused else ""))
        else:
            first = results[0]
            self.r_name.configure(text="Unknown" if first["ok"] else "-", fg=T["error"] if first["ok"] else T["muted"])
            self.r_info.configure(text=f"ID: -    Similarity: {first['score']:.3f}" if first["score"] else "ID: -    Similarity: -")
            self.r_status.configure(text="Recognition status: " + ("unknown face" if first["ok"] else
                                                                   "low quality - " + first["msg"]))
        unknown_n = sum(1 for r in results if r["ok"] and not r["pid"])
        self.warn.configure(text=f"Warning: {unknown_n} unknown face(s) in view" if unknown_n else
                            ("No enrolled people yet - enroll someone first" if not self.app.engine.ids else ""))

    def queue_pending(self, r):
        pid = r["pid"]
        if self.cur_pending and self.cur_pending[0] == pid:
            return
        if any(p[0] == pid for p in self.pending):
            return
        self.pending.append((pid, r["name"], r["score"]))
        self.show_pending()

    def show_pending(self):
        if self.cur_pending or not self.pending:
            return
        self.cur_pending = self.pending.popleft()
        pid, name, score = self.cur_pending
        self.confirm_lbl.configure(text=f"Mark {self.action_c.get().lower()} for {name} ({pid}), similarity {score:.2f}?")
        self.confirm.pack(fill="x", padx=12, pady=(8, 0), before=self.panel)

    def confirm_pending(self):
        if self.cur_pending:
            pid, name, score = self.cur_pending
            self.cur_pending = None
            self.commit(pid, name, score, "Manual confirm")
        self.confirm.pack_forget()
        self.show_pending()

    def skip_pending(self):
        if self.cur_pending:
            self.last_event[self.cur_pending[0]] = time.time() + 20      # do not ask again straight away
            self.cur_pending = None
        self.confirm.pack_forget()
        self.show_pending()

    def commit(self, pid, name, score, source):
        att, ctx = self.app.att, self.ctx()
        self.last_event[pid] = time.time()
        stamp = datetime.now().strftime("%H:%M:%S")
        try:
            if self.action_c.get() == "Check-in":
                code, rec = att.mark_check_in(pid, name, ctx, score, source)
                if code == "created":
                    late = rec["status"] == "Late"
                    text, tag = ("Checked in (LATE)" if late else "Checked in"), ("late" if late else "good")
                else:
                    text, tag = "Already marked", "muted"
                    self.db.alert("Duplicate attendance", f"{name} ({pid}) was already marked for this class/session/date",
                                  f"Existing check-in: {rec['check_in'] if rec else '?'}")
            else:
                code, rec = att.mark_check_out(pid, ctx, score, source)
                text, tag = {"ok": ("Checked out", "good"), "no_checkin": ("No check-in found", "bad"),
                             "already": ("Already checked out", "muted"),
                             "too_soon": ("Too soon after check-in", "muted")}[code]
        except sqlite3.Error as e:
            self.db.alert("Database error", "Could not save attendance", str(e))
            self.app.error(f"Could not save attendance: {e}")
            return
        self.events.insert_top((stamp, f"{name} ({pid})", text, f"{score:.2f}"), tag)
        self.r_status.configure(text=f"Recognition status: {text}")
        self.update_count()

    def on_show(self):
        self.refresh_lists()
        if not self.defaults_applied:
            self.apply_defaults()
        self.update_count()

    def on_hide(self):
        self.stop()          # always release the camera when leaving the page


PHONE_RE = re.compile(r"^\+?[0-9 \-()]{7,20}$")


def validate_person_fields(v, db, check_id=True):
    """Shared validation for the enrolment form and the edit dialog. Returns an error string or None."""
    if check_id:
        if not ID_RE.match(v["person_id"]):
            return "Person ID is required: letters, digits, '-' or '_' only (max 30 characters)."
        if db.person_exists(v["person_id"]):
            return f"Person ID '{v['person_id']}' already exists. Choose a different ID."
    n = v["name"]
    if len(n) < 2 or len(n) > 80 or not any(c.isalpha() for c in n):
        return "Full name is required (2-80 characters, must contain letters)."
    if v["email"] and not EMAIL_RE.match(v["email"]):
        return "The email address is not valid."
    if v["g_email"] and not EMAIL_RE.match(v["g_email"]):
        return "The guardian email address is not valid."
    for key, label in (("phone", "Contact number"), ("g_phone", "Guardian contact")):
        if v[key] and not PHONE_RE.match(v[key]):
            return f"{label} is not valid. Use digits, optionally starting with +country code."
    return None


class EnrollPage(Page):
    title = "Enroll Person"
    MIN_SAMPLES = 3

    def build(self):
        self.cam, self.after_id, self.photo, self.last_seq = None, None, None, -1
        self.samples, self.auto_left, self.auto_id, self.auto_tries = [], 0, None, 0
        self.grid_columnconfigure(0, weight=2, minsize=420)
        self.grid_columnconfigure(1, weight=3)
        self.grid_rowconfigure(0, weight=1)
        self.vars = {k: tk.StringVar() for k in ("id", "name", "email", "phone", "g_name", "g_phone", "g_email")}

        sf = ScrollFrame(self)
        sf.grid(row=0, column=0, sticky="nsew", padx=(14, 7), pady=14)
        form = Card(sf.body)
        form.pack(fill="both", expand=True)
        lbl(form, "Person details", "h2", bg=T["card"]).pack(anchor="w", padx=14, pady=(12, 4))
        g = tk.Frame(form, bg=T["card"])
        g.pack(fill="x", padx=8)
        g.grid_columnconfigure((0, 1), weight=1)
        bg = T["card"]
        field_row(g, "Person ID *", lambda p: entry(p, self.vars["id"]), 0, 0, bg=bg)
        field_row(g, "Full name *", lambda p: entry(p, self.vars["name"]), 0, 1, bg=bg)
        self.role = field_row(g, "Role", lambda p: ttk.Combobox(p, values=ROLES, state="readonly"), 1, 0, bg=bg)
        self.role.set("Student")
        self.dept = field_row(g, "Department", lambda p: ttk.Combobox(p), 1, 1, bg=bg)
        self.class_c = field_row(g, "Class", lambda p: IdCombo(p), 2, 0, 2, bg=bg)
        field_row(g, "Email (optional)", lambda p: entry(p, self.vars["email"]), 3, 0, bg=bg)
        field_row(g, "Contact number (optional)", lambda p: entry(p, self.vars["phone"]), 3, 1, bg=bg)
        lbl(g, "Parent / guardian (optional)", "bold", bg=bg).grid(row=4, column=0, columnspan=2, sticky="w", padx=6,
                                                                  pady=(10, 0))
        field_row(g, "Guardian name", lambda p: entry(p, self.vars["g_name"]), 5, 0, 2, bg=bg)
        field_row(g, "Guardian contact (WhatsApp / phone)", lambda p: entry(p, self.vars["g_phone"]), 6, 0, bg=bg)
        field_row(g, "Guardian email", lambda p: entry(p, self.vars["g_email"]), 6, 1, bg=bg)
        self.form_msg = lbl(form, "", "error", bg=T["card"], wraplength=380, justify="left")
        self.form_msg.pack(anchor="w", padx=14, pady=(8, 0))
        row = tk.Frame(form, bg=T["card"])
        row.pack(fill="x", padx=12, pady=12)
        Btn(row, "Save person", self.save, "primary").pack(side="left", padx=(0, 6))
        Btn(row, "Cancel enrollment", self.cancel, "secondary").pack(side="left")

        right = Card(self)
        right.grid(row=0, column=1, sticky="nsew", padx=(7, 14), pady=14)
        bar = tk.Frame(right, bg=T["card"])
        bar.pack(fill="x", padx=12, pady=(10, 4))
        self.b_start = Btn(bar, "Start camera", self.start, "primary")
        self.b_stop = Btn(bar, "Stop camera", self.stop, "danger")
        self.b_cap = Btn(bar, "Capture sample", self.capture, "success")
        self.b_auto = Btn(bar, "Capture 5 samples", lambda: self.auto(5), "secondary")
        for b in (self.b_start, self.b_stop, self.b_cap, self.b_auto):
            b.pack(side="left", padx=(0, 6))
        holder = tk.Frame(right, bg="#000000", height=300)
        holder.pack(fill="both", expand=True, padx=12)
        holder.pack_propagate(False)
        self.holder = holder
        self.video = tk.Label(holder, bg="#000000", fg="#94A3B8", text="Camera is off", font=F["h2"])
        self.video.pack(fill="both", expand=True)
        info = tk.Frame(right, bg=T["card"])
        info.pack(fill="x", padx=12, pady=(8, 0))
        self.counter = lbl(info, "", "h2", bg=T["card"])
        self.counter.pack(side="left")
        Btn(info, "Clear all", self.clear_samples, "secondary").pack(side="right")
        Btn(info, "Undo last", self.undo, "secondary").pack(side="right", padx=6)
        self.strip = tk.Frame(right, bg=T["card"], height=72)
        self.strip.pack(fill="x", padx=12, pady=6)
        self.hint = lbl(right, "Capture at least 3 samples. Vary your pose slightly between samples: face the camera, "
                              "turn a little left, a little right, and change expression. One face only.",
                        "small", bg=T["card"], wraplength=520, justify="left")
        self.hint.pack(anchor="w", padx=14)
        self.msg = lbl(right, "", bg=T["card"], wraplength=520, justify="left")
        self.msg.pack(anchor="w", padx=14, pady=(4, 12))
        self.refresh_counter()
        self.set_buttons()

    def set_buttons(self):
        run = self.cam is not None
        self.b_start.set_enabled(not run)
        self.b_stop.set_enabled(run)
        self.b_cap.set_enabled(run)
        self.b_auto.set_enabled(run)

    def say(self, text, kind="error"):
        self.msg.configure(text=text, fg={"error": T["error"], "success": T["success"], "warning": T["warning"]}.get(kind, T["text"]))

    # -- camera --------------------------------------------------------------------------------------
    def start(self):
        if self.cam:
            return
        if not self.app.require_models():
            return
        eng = self.app.engine
        self.cam = CameraThread(safe_int(self.db.get("camera_index"), 0), self.db.get("camera_res"),
                                lambda f: eng.analyse(f, recognise=False))
        self.cam.start()
        self.last_seq = -1
        self.app.camera_status = "Running (enrollment)"
        self.set_buttons()
        self.say("Starting camera...", "info")
        self.after_id = self.after(40, self._tick)

    def stop(self):
        if self.auto_id:
            self.after_cancel(self.auto_id)
            self.auto_id = None
        self.auto_left = 0
        if self.after_id:
            try:
                self.after_cancel(self.after_id)
            except tk.TclError:
                pass
            self.after_id = None
        if self.cam:
            self.cam.stop()
            self.cam = None
            self.app.camera_status = "Stopped"
        try:
            self.video.configure(image="", text="Camera is off")
            self.video.image = None
            self.set_buttons()
        except tk.TclError:
            pass

    def _tick(self):
        self.after_id = None
        if not self.cam:
            return
        if self.cam.error and not self.cam.is_alive():
            msg = self.cam.error
            self.stop()
            self.db.alert("Camera error", msg)
            self.app.warn(msg)
            return
        frame, results, seq = self.cam.latest()
        if frame is not None and seq != self.last_seq:
            self.last_seq = seq
            bw, bh = max(self.holder.winfo_width(), 320), max(self.holder.winfo_height(), 240)
            self.photo = render_frame(frame, [dict(r, pid=None, name="Face", score=0.0) for r in results], bw, bh)
            self.video.configure(image=self.photo, text="")
            self.video.image = self.photo
            if len(results) > 1:
                self.say("Multiple faces detected - only one person should be in view.", "warning")
        self.after_id = self.after(30, self._tick)

    # -- samples ---------------------------------------------------------------------------------------
    def capture(self, from_auto=False):
        if not self.cam:
            self.say("Start the camera first.")
            return False
        frame, _, _ = self.cam.latest()
        if frame is None:
            self.say("No frame received from the camera yet.")
            return False
        eng = self.app.engine
        try:
            faces = eng.detect(frame)
            if len(faces) == 0:
                self.say("No face detected. Face the camera in good light.")
                return False
            if len(faces) > 1:
                self.say("Multiple faces detected. Make sure only one person is in view.")
                return False
            ok, why = eng.quality(frame, faces[0])
            if not ok:
                self.say(f"Sample rejected: {why}.", "warning")
                return False
            emb = eng.embed(frame, faces[0])
        except Exception as e:  # noqa
            log_exc("capture")
            self.say(f"Could not process the frame: {e}")
            return False
        if self.samples:
            mean = FaceEngine._unit(np.mean([s[0] for s in self.samples], axis=0))
            if float(mean @ emb) < 0.30:
                self.say("This sample looks like a different person from the earlier samples. Clear samples to restart.",
                         "warning")
                return False
        x, y, w, h = [int(v) for v in faces[0][:4]]
        crop = frame[max(0, y):y + h, max(0, x):x + w]
        thumb = ImageTk.PhotoImage(Image.fromarray(cv2.cvtColor(cv2.resize(crop, (64, 64)), cv2.COLOR_BGR2RGB)))
        self.samples.append((emb, float(faces[0][14]), thumb))
        self.refresh_counter()
        self.say(f"Sample {len(self.samples)} captured.", "success")
        return True

    def auto(self, n):
        if not self.cam:
            self.say("Start the camera first.")
            return
        self.auto_left, self.auto_tries = n, 0
        self._auto_step()

    def _auto_step(self):
        self.auto_id = None
        if self.auto_left <= 0 or not self.cam:
            return
        self.auto_tries += 1
        if self.capture(True):
            self.auto_left -= 1
        if self.auto_tries > 25:
            self.say("Auto-capture stopped: could not get enough valid samples.", "warning")
            self.auto_left = 0
            return
        if self.auto_left > 0:
            self.auto_id = self.after(900, self._auto_step)
        else:
            self.say(f"Captured {len(self.samples)} samples in total.", "success")

    def undo(self):
        if self.samples:
            self.samples.pop()
            self.refresh_counter()

    def clear_samples(self):
        self.samples.clear()
        self.refresh_counter()

    def refresh_counter(self):
        n = len(self.samples)
        self.counter.configure(text=f"Samples: {n}  (minimum {self.MIN_SAMPLES})",
                               fg=T["success"] if n >= self.MIN_SAMPLES else T["warning"])
        for w in self.strip.winfo_children():
            w.destroy()
        for s in self.samples:
            tk.Label(self.strip, image=s[2], bg=T["card"]).pack(side="left", padx=2)

    # -- save / cancel ------------------------------------------------------------------------------------
    def read(self):
        v = {k: self.vars[k].get().strip() for k in self.vars}
        return dict(person_id=v["id"], name=" ".join(v["name"].split()), role=self.role.get() or "Student",
                    department=self.dept.get().strip(), email=v["email"], phone=v["phone"], g_name=v["g_name"],
                    g_phone=v["g_phone"], g_email=v["g_email"])

    def save(self):
        d = self.read()
        err = validate_person_fields(d, self.db)
        if not err and len(self.samples) < self.MIN_SAMPLES:
            err = f"At least {self.MIN_SAMPLES} valid face samples are required (you have {len(self.samples)})."
        self.form_msg.configure(text=err or "")
        if err:
            return
        eng = self.app.engine
        mean = FaceEngine._unit(np.mean([s[0] for s in self.samples], axis=0))
        pid, name, score = eng.match(mean)
        if pid and not self.app.ask(f"This face looks like {name} (ID {pid}), similarity {score:.2f}, who is already "
                                    f"enrolled.\n\nEnroll as a new person anyway?"):
            return
        try:
            self.db.add_person(d, [(s[0], s[1]) for s in self.samples], self.class_c.get_id())
        except sqlite3.Error as e:
            self.db.alert("Database error", "Could not save a new person", str(e))
            self.app.error(f"Could not save: {e}")
            return
        eng.reload_gallery()
        self.app.toast(f"{d['name']} enrolled with {len(self.samples)} samples.", "success")
        self.reset_form()

    def reset_form(self):
        for v in self.vars.values():
            v.set("")
        self.role.set("Student")
        self.dept.set("")
        self.class_c.set_id(None)
        self.samples.clear()
        self.refresh_counter()
        self.form_msg.configure(text="")
        self.say("")

    def cancel(self):
        self.stop()
        self.reset_form()

    def on_show(self):
        self.class_c.set_items([(r["id"], f'{r["code"]} - {r["name"]}') for r in self.db.list_classes()],
                               "(no class)")
        self.dept["values"] = self.db.departments()
        self.set_buttons()

    def on_hide(self):
        self.stop()        # samples and typed values are kept; only the camera is released


# ----------------------------------------------------------------------------
class PeoplePage(Page):
    title = "People Management"

    def build(self):
        self.search = tk.StringVar()
        c = Card(self)
        c.pack(fill="both", expand=True, padx=14, pady=14)
        f = tk.Frame(c, bg=T["card"])
        f.pack(fill="x", padx=10, pady=(10, 0))
        f.grid_columnconfigure((0, 1, 2, 3), weight=1)
        field_row(f, "Search by ID or name", lambda p: entry(p, self.search), 0, 0, bg=T["card"])
        self.role_c = field_row(f, "Role", lambda p: ttk.Combobox(p, state="readonly"), 0, 1, bg=T["card"])
        self.dept_c = field_row(f, "Department", lambda p: ttk.Combobox(p, state="readonly"), 0, 2, bg=T["card"])
        self.class_c = field_row(f, "Class", lambda p: IdCombo(p), 0, 3, bg=T["card"])
        self.search.trace_add("write", lambda *a: self.refresh())
        for w in (self.role_c, self.dept_c, self.class_c):
            w.bind("<<ComboboxSelected>>", lambda e: self.refresh())
        bar = self.toolbar(c)
        for text, kind, fn in [("View details", "secondary", self.details), ("Attendance history", "secondary", self.history),
                               ("Edit", "secondary", self.edit), ("Delete", "danger", self.delete),
                               ("Clear filters", "ghost", self.clear)]:
            Btn(bar, text, fn, kind).pack(side="left", padx=(0, 6))
        self.count = lbl(bar, "", "muted", bg=T["card"])
        self.count.pack(side="right")
        self.table = Table(c, [("id", "ID", 90), ("name", "Name", 170), ("role", "Role", 90), ("dept", "Department", 130),
                               ("cls", "Classes", 130), ("n", "Face samples", 90, "center"), ("email", "Email", 170),
                               ("phone", "Phone", 110)], height=14, on_double=self.details)
        self.table.pack(fill="both", expand=True, padx=10, pady=(0, 10))

    def refresh_filters(self):
        self.role_c["values"] = ["All roles"] + ROLES
        self.dept_c["values"] = ["All departments"] + self.db.departments()
        if not self.role_c.get():
            self.role_c.set("All roles")
        if not self.dept_c.get():
            self.dept_c.set("All departments")
        self.class_c.set_items([(r["id"], f'{r["code"]} - {r["name"]}') for r in self.db.list_classes()], "All classes")

    def refresh(self):
        role = self.role_c.get()
        dept = self.dept_c.get()
        rows = self.db.list_people(self.search.get().strip(), "" if role in ("", "All roles") else role,
                                   "" if dept in ("", "All departments") else dept, self.class_c.get_id())
        self.table.fill([(r["person_id"], r["name"], r["role"], r["department"] or "-", r["classes"] or "-",
                          r["samples"], r["email"] or "-", r["phone"] or "-") for r in rows],
                        iids=[r["person_id"] for r in rows], tags=["bad" if r["samples"] < 3 else None for r in rows])
        self.count.configure(text=f"{len(rows)} people")

    def clear(self):
        self.search.set("")
        self.role_c.set("All roles")
        self.dept_c.set("All departments")
        self.class_c.set_id(None)
        self.refresh()

    def need_sel(self):
        s = self.table.selected()
        if not s:
            self.app.warn("Select a person in the table first.")
        return s

    def details(self):
        pid = self.need_sel()
        if not pid:
            return
        p = self.db.get_person(pid)
        n_att = self.db.scalar("SELECT COUNT(*) FROM attendance_records WHERE person_id=?", (pid,))
        cls = self.db.q("""SELECT c.name FROM class_enrollment e JOIN classes c ON c.id=e.class_id WHERE e.person_id=?""", (pid,))
        show_info_dialog(self.app, "Person details", [
            ("Person ID", p["person_id"]), ("Name", p["name"]), ("Role", p["role"]), ("Department", p["department"]),
            ("Classes", ", ".join(r[0] for r in cls)), ("Email", p["email"]), ("Phone", p["phone"]),
            ("Guardian", p["g_name"]), ("Guardian contact", p["g_phone"]), ("Guardian email", p["g_email"]),
            ("Face samples", p["samples"]), ("Attendance records", n_att), ("Enrolled on", p["created_at"])])

    def history(self):
        pid = self.need_sel()
        if not pid:
            return
        rows = self.db.q("SELECT * FROM attendance_records WHERE person_id=? ORDER BY check_in DESC", (pid,))
        data = []
        for r in rows:
            a, b = parse_dt(r["check_in"]), parse_dt(r["check_out"])
            data.append((r["att_date"], r["class_name"] or "-", r["session_name"] or "-", r["check_in"][11:19],
                         (r["check_out"] or "")[11:19], fmt_duration((b - a).total_seconds()) if a and b and b > a else "-",
                         r["status"]))
        show_table_dialog(self.app, f"Attendance history - {self.db.get_person(pid)['name']}",
                          [("d", "Date", 90), ("c", "Class", 130), ("s", "Session", 110), ("i", "In", 70), ("o", "Out", 70),
                           ("h", "Duration", 80), ("st", "Status", 70)], data,
                          tags=["late" if r["status"] == "Late" else None for r in rows])

    def edit(self):
        pid = self.need_sel()
        if not pid:
            return
        p = self.db.get_person(pid)
        fields = [dict(key="person_id", label="Person ID (cannot be changed)", readonly=True),
                  dict(key="name", label="Full name"), dict(key="role", label="Role", kind="combo", values=ROLES),
                  dict(key="department", label="Department", kind="combo", values=self.db.departments()),
                  dict(key="email", label="Email"), dict(key="phone", label="Contact number"),
                  dict(key="g_name", label="Guardian name"), dict(key="g_phone", label="Guardian contact"),
                  dict(key="g_email", label="Guardian email")]
        init = {k: (p[k] or "") for k in ("person_id", "name", "role", "department", "email", "phone", "g_name",
                                           "g_phone", "g_email")}
        res = ask_form(self.app, "Edit person", fields, init, lambda v: validate_person_fields(v, self.db, False))
        if res:
            res["person_id"] = pid
            try:
                self.db.update_person(res)
            except sqlite3.Error as e:
                self.app.error(f"Could not update: {e}")
                return
            self.app.engine.reload_gallery()
            self.refresh_filters()
            self.refresh()
            self.app.toast("Person updated.", "success")

    def delete(self):
        pid = self.need_sel()
        if not pid:
            return
        p = self.db.get_person(pid)
        n = self.db.scalar("SELECT COUNT(*) FROM attendance_records WHERE person_id=?", (pid,))
        if not self.app.ask(f"Delete {p['name']} ({pid})?\n\nTheir face samples, guardian details and class "
                            f"memberships are removed.\nTheir {n} attendance record(s) are KEPT for history.",
                            danger=True):
            return
        if not self.app.require_pin("delete a person"):
            return
        try:
            self.db.delete_person(pid)
        except sqlite3.Error as e:
            self.db.alert("Database error", "Could not delete person", str(e))
            self.app.error(f"Could not delete: {e}")
            return
        self.app.engine.reload_gallery()
        self.refresh_filters()
        self.refresh()
        self.app.toast("Person deleted. Attendance history was preserved.", "success")

    def on_show(self):
        self.refresh_filters()
        self.refresh()


# ----------------------------------------------------------------------------
class RecordsPage(Page):
    title = "Attendance Records"
    SORTS = {"Newest first": "check_in DESC", "Oldest first": "check_in ASC", "Name A-Z": "person_name, check_in",
             "Class, then date": "class_name, att_date DESC"}

    def build(self):
        self.v = {k: tk.StringVar() for k in ("search", "date", "dfrom", "dto")}
        c = Card(self)
        c.pack(fill="both", expand=True, padx=14, pady=14)
        f = tk.Frame(c, bg=T["card"])
        f.pack(fill="x", padx=10, pady=(10, 0))
        f.grid_columnconfigure((0, 1, 2, 3, 4), weight=1)
        bg = T["card"]
        field_row(f, "Search name / ID", lambda p: entry(p, self.v["search"]), 0, 0, bg=bg)
        field_row(f, "Date (YYYY-MM-DD)", lambda p: entry(p, self.v["date"]), 0, 1, bg=bg)
        field_row(f, "From date", lambda p: entry(p, self.v["dfrom"]), 0, 2, bg=bg)
        field_row(f, "To date", lambda p: entry(p, self.v["dto"]), 0, 3, bg=bg)
        self.sort_c = field_row(f, "Sort", lambda p: ttk.Combobox(p, values=list(self.SORTS), state="readonly"), 0, 4, bg=bg)
        self.class_c = field_row(f, "Class", lambda p: IdCombo(p), 1, 0, bg=bg)
        self.sess_c = field_row(f, "Session", lambda p: IdCombo(p), 1, 1, bg=bg)
        self.loc_c = field_row(f, "Location", lambda p: IdCombo(p), 1, 2, bg=bg)
        self.src_c = field_row(f, "Source", lambda p: IdCombo(p), 1, 3, bg=bg)
        self.sort_c.set("Newest first")
        for w in (self.sort_c, self.class_c, self.sess_c, self.loc_c, self.src_c):
            w.bind("<<ComboboxSelected>>", lambda e: self.refresh())
        for e in self.v.values():
            e.trace_add("write", lambda *a: self._debounce())
        self._deb = None
        bar = self.toolbar(c)
        for text, kind, fn in [("Apply filters", "primary", self.refresh), ("Clear filters", "ghost", self.clear),
                               ("View details", "secondary", self.details),
                               ("Manual check-out", "secondary", self.manual_checkout),
                               ("Add manual record", "secondary", self.manual_add),
                               ("Export CSV", "secondary", self.export)]:
            Btn(bar, text, fn, kind).pack(side="left", padx=(0, 6))
        self.count = lbl(bar, "", "muted", bg=T["card"])
        self.count.pack(side="right")
        self.table = Table(c, [("id", "ID", 70), ("name", "Name", 130), ("date", "Date", 85), ("in", "Check-in", 70),
                               ("out", "Check-out", 75), ("cls", "Class", 110), ("sess", "Session", 100),
                               ("loc", "Location", 90), ("score", "Score", 55), ("src", "Source", 95),
                               ("st", "Status", 65), ("dur", "Duration", 80)], height=13, on_double=self.details)
        self.table.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        self.rows = {}

    def _debounce(self):
        if self._deb:
            self.after_cancel(self._deb)
        self._deb = self.after(350, self.refresh)

    def refresh_lists(self):
        self.class_c.set_items([(r["id"], f'{r["code"]} - {r["name"]}') for r in self.db.list_classes()], "All classes")
        self.sess_c.set_items([(r["id"], r["name"]) for r in self.db.list_named("sessions")], "All sessions")
        self.loc_c.set_items([(r["name"], r["name"]) for r in self.db.list_named("locations")], "All locations")
        self.src_c.set_items([(s, s) for s in SOURCES], "All sources")

    def query(self):
        """Build the filtered query. Returns (sql, params) or raises ValueError for bad dates."""
        sql, pr = "SELECT * FROM attendance_records WHERE 1=1", []
        s = self.v["search"].get().strip()
        if s:
            sql += " AND (person_name LIKE ? OR person_id LIKE ?)"
            pr += [f"%{s}%"] * 2
        for key, op in (("date", "="), ("dfrom", ">="), ("dto", "<=")):
            t = self.v[key].get().strip()
            if t:
                if not parse_date(t):
                    raise ValueError(f"'{t}' is not a valid date. Use YYYY-MM-DD.")
                sql += f" AND att_date {op} ?"
                pr.append(t)
        for combo, col in ((self.class_c, "class_id"), (self.sess_c, "session_id"), (self.loc_c, "location_name"),
                           (self.src_c, "source")):
            if combo.get_id() is not None:
                sql += f" AND {col}=?"
                pr.append(combo.get_id())
        return sql + " ORDER BY " + self.SORTS.get(self.sort_c.get(), "check_in DESC"), pr

    def refresh(self):
        try:
            sql, pr = self.query()
        except ValueError as e:
            self.count.configure(text=str(e), fg=T["error"])
            return
        rows = self.db.q(sql, pr)
        self.rows = {str(r["id"]): r for r in rows}
        out = []
        for r in rows:
            a, b = parse_dt(r["check_in"]), parse_dt(r["check_out"])
            out.append((r["person_id"], r["person_name"], r["att_date"], r["check_in"][11:19], (r["check_out"] or "")[11:19],
                        r["class_name"] or "-", r["session_name"] or "-", r["location_name"] or "-",
                        "" if r["similarity"] is None else f'{r["similarity"]:.2f}', r["source"], r["status"],
                        fmt_duration((b - a).total_seconds()) if a and b and b > a else "-"))
        self.table.fill(out, iids=[r["id"] for r in rows], tags=["late" if r["status"] == "Late" else None for r in rows])
        self.count.configure(text=f"{len(rows)} records", fg=T["muted"])

    def clear(self):
        for e in self.v.values():
            e.set("")
        for c in (self.class_c, self.sess_c, self.loc_c, self.src_c):
            c.set_id(None)
        self.sort_c.set("Newest first")
        self.refresh()

    def sel(self):
        s = self.table.selected()
        if not s:
            self.app.warn("Select a record first.")
            return None
        return self.rows.get(s) or self.db.q1("SELECT * FROM attendance_records WHERE id=?", (s,))

    def details(self):
        r = self.sel()
        if not r:
            return
        ev = self.db.q("SELECT event_type, ts, source FROM attendance_events WHERE record_id=? ORDER BY ts", (r["id"],))
        a, b = parse_dt(r["check_in"]), parse_dt(r["check_out"])
        show_info_dialog(self.app, "Attendance details", [
            ("Person", f'{r["person_name"]} ({r["person_id"]})'), ("Date", r["att_date"]), ("Check-in", r["check_in"]),
            ("Check-out", r["check_out"] or "Not recorded"), ("Class", r["class_name"]), ("Session", r["session_name"]),
            ("Location", r["location_name"]), ("Scheduled start", r["scheduled_start"] or "No timetable slot"),
            ("Status", r["status"]), ("Similarity", "" if r["similarity"] is None else f'{r["similarity"]:.3f}'),
            ("Source", r["source"]), ("Check-out source", r["checkout_source"]),
            ("Duration", fmt_duration((b - a).total_seconds()) if a and b and b > a else "Not available"),
            ("Events", "; ".join(f'{e[0].replace("_", "-")} {e[1][11:19]} ({e[2]})' for e in ev))])

    def manual_checkout(self):
        r = self.sel()
        if not r:
            return
        if r["check_out"]:
            self.app.warn("This record already has a check-out time.")
            return
        if not self.app.require_pin("record a manual check-out"):
            return
        default = datetime.now().strftime("%H:%M") if r["att_date"] == str(date.today()) else ""
        res = ask_form(self.app, f"Manual check-out - {r['person_name']}",
                       [dict(key="t", label=f"Check-out time (HH:MM on {r['att_date']}, or YYYY-MM-DD HH:MM)")],
                       {"t": default}, lambda v: None if self._parse_when(v["t"], r["att_date"]) else "Enter a valid time.")
        if res:
            ok, msg = self.app.att.manual_checkout(r["id"], self._parse_when(res["t"], r["att_date"]))
            if ok:
                self.app.toast(msg, "success")
            else:
                self.app.warn(msg)
            self.refresh()

    @staticmethod
    def _parse_when(text, day):
        for fmt, val in (("%Y-%m-%d %H:%M", text), ("%Y-%m-%d %H:%M", f"{day} {text}")):
            try:
                return datetime.strptime(val, fmt)
            except ValueError:
                continue
        return None

    def manual_add(self):
        people = self.db.list_people()
        if not people:
            self.app.warn("There are no registered people yet.")
            return
        if not self.app.require_pin("add a manual attendance record"):
            return
        fields = [dict(key="pid", label="Person", kind="choice", values=[(p["person_id"], f'{p["person_id"]} - {p["name"]}') for p in people]),
                  dict(key="cid", label="Class", kind="choice", values=[(None, "(no class)")] + [(c["id"], c["name"]) for c in self.db.list_classes()]),
                  dict(key="sid", label="Session", kind="choice", values=[(None, "(no session)")] + [(s["id"], s["name"]) for s in self.db.list_named("sessions")]),
                  dict(key="lid", label="Location", kind="choice", values=[(None, "(no location)")] + [(s["id"], s["name"]) for s in self.db.list_named("locations")]),
                  dict(key="day", label="Date (YYYY-MM-DD)"), dict(key="tm", label="Check-in time (HH:MM)")]

        def check(v):
            if not v["pid"]:
                return "Choose a person."
            if not parse_date(v["day"]) or not parse_hm(v["tm"]):
                return "Enter a valid date and time."
            if datetime.strptime(f'{v["day"]} {parse_hm(v["tm"])}', "%Y-%m-%d %H:%M") > datetime.now():
                return "A check-in cannot be in the future."
        res = ask_form(self.app, "Add manual attendance", fields,
                       {"day": str(date.today()), "tm": datetime.now().strftime("%H:%M")}, check, "Add record")
        if not res:
            return
        when = datetime.strptime(f'{res["day"]} {parse_hm(res["tm"])}', "%Y-%m-%d %H:%M")
        slot = self.app.att.find_slot(res["cid"], when) if res["cid"] else None
        ctx = self.app.att.context(res["cid"], res["sid"] or (slot["session_id"] if slot else 0),
                                   res["lid"] or (slot["location_id"] if slot else 0), slot["id"] if slot else 0)
        p = self.db.get_person(res["pid"])
        code, _ = self.app.att.mark_check_in(p["person_id"], p["name"], ctx, None, "Manual entry", when)
        if code == "duplicate":
            self.app.warn("That person already has attendance for this class/session/date.")
        else:
            self.app.toast("Manual record added.", "success")
        self.refresh()

    def export(self):
        try:
            sql, pr = self.query()
        except ValueError as e:
            self.app.warn(str(e))
            return
        df = self.db.df(sql, pr)
        if df.empty:
            self.app.warn("There are no records to export with the current filters.")
            return
        path = filedialog.asksaveasfilename(parent=self.app, defaultextension=".csv", filetypes=[("CSV", "*.csv")],
                                            initialdir=str(EXPORT_DIR), initialfile=f"attendance_{date.today()}.csv")
        if not path:
            return
        try:
            def dur(r):
                a, b = parse_dt(r.check_in), parse_dt(r.check_out)
                return fmt_duration((b - a).total_seconds()) if a and b and b > a else "Not available"
            out = pd.DataFrame({"Person ID": df.person_id, "Name": df.person_name, "Date": df.att_date,
                                "Check-in": df.check_in, "Check-out": df.check_out, "Class": df.class_name,
                                "Session": df.session_name, "Location": df.location_name, "Similarity": df.similarity,
                                "Source": df.source, "Status": df.status, "Duration": df.apply(dur, axis=1)})
            out.to_csv(path, index=False, encoding="utf-8-sig")
            self.app.toast(f"Exported {len(out)} records to {Path(path).name}", "success")
        except OSError as e:
            self.app.error(f"Could not write the file: {e}")

    def on_show(self):
        self.refresh_lists()
        self.refresh()


# ----------------------------------------------------------------------------
class AnalyticsPage(Page):
    title = "Analytics & Reports"
    VIEWS = ["Daily attendance %", "Weekly trend", "Monthly summary", "Class-wise", "Department-wise",
             "Session-wise", "Late attendance", "Attendance % per person", "Most frequently present",
             "Low attendance", "Heatmap"]
    HEAT = {"Hour-wise (hour x weekday)": "hour", "Day-wise (month x day)": "day", "Weekly pattern (week x weekday)": "week"}

    def build(self):
        self.v = {"from": tk.StringVar(value=str(date.today() - timedelta(days=30))),
                  "to": tk.StringVar(value=str(date.today()))}
        self.grid_columnconfigure(0, weight=3)
        self.grid_columnconfigure(1, weight=1, minsize=330)
        self.grid_rowconfigure(1, weight=1)
        top = Card(self)
        top.grid(row=0, column=0, columnspan=2, sticky="ew", padx=14, pady=(14, 6))
        f = tk.Frame(top, bg=T["card"])
        f.pack(fill="x", padx=8, pady=6)
        f.grid_columnconfigure((0, 1, 2, 3, 4, 5, 6), weight=1)
        bg = T["card"]
        self.view_c = field_row(f, "Chart", lambda p: ttk.Combobox(p, values=self.VIEWS, state="readonly"), 0, 0, bg=bg)
        self.heat_c = field_row(f, "Heatmap mode", lambda p: ttk.Combobox(p, values=list(self.HEAT), state="readonly"), 0, 1, bg=bg)
        field_row(f, "From", lambda p: entry(p, self.v["from"]), 0, 2, bg=bg)
        field_row(f, "To", lambda p: entry(p, self.v["to"]), 0, 3, bg=bg)
        self.class_c = field_row(f, "Class", lambda p: IdCombo(p), 0, 4, bg=bg)
        self.dept_c = field_row(f, "Department", lambda p: ttk.Combobox(p, state="readonly"), 0, 5, bg=bg)
        self.sort_c = field_row(f, "Sort people", lambda p: ttk.Combobox(
            p, values=["Highest first", "Lowest first"], state="readonly"), 0, 6, bg=bg)
        self.view_c.set(self.VIEWS[7])
        self.heat_c.set(list(self.HEAT)[0])
        self.sort_c.set("Highest first")
        for w in (self.view_c, self.heat_c, self.class_c, self.dept_c, self.sort_c):
            w.bind("<<ComboboxSelected>>", lambda e: self.refresh())
        stats = tk.Frame(top, bg=T["card"])
        stats.pack(fill="x", padx=14, pady=(0, 8))
        self.stat_lbl = lbl(stats, "", bg=T["card"], justify="left")
        self.stat_lbl.pack(side="left")
        Btn(stats, "Refresh", self.refresh, "primary").pack(side="right")

        cc = Card(self)
        cc.grid(row=1, column=0, sticky="nsew", padx=(14, 7), pady=(0, 14))
        self.chart = ChartPanel(cc, figsize=(7, 4.5))
        self.chart.pack(fill="both", expand=True, padx=8, pady=8)
        pc = Card(self)
        pc.grid(row=1, column=1, sticky="nsew", padx=(7, 14), pady=(0, 14))
        lbl(pc, "Attendance per person", "h2", bg=T["card"]).pack(anchor="w", padx=12, pady=(10, 0))
        self.thr_lbl = lbl(pc, "", "small", bg=T["card"])
        self.thr_lbl.pack(anchor="w", padx=12)
        self.table = Table(pc, [("name", "Name", 110), ("p", "Present", 55, "center"), ("s", "Scheduled", 65, "center"),
                                ("pct", "%", 55, "center")], height=14, on_double=self.open_report)
        self.table.pack(fill="both", expand=True, padx=8, pady=6)
        Btn(pc, "Open monthly report", self.open_report, "secondary").pack(anchor="w", padx=12, pady=(0, 10))
        self.pp = pd.DataFrame()

    def filters(self):
        a, b = parse_date(self.v["from"].get()), parse_date(self.v["to"].get())
        if not a or not b or a > b:
            raise ValueError("Enter valid From / To dates (YYYY-MM-DD) with From before To.")
        d = self.dept_c.get()
        return a, b, self.class_c.get_id(), "" if d in ("", "All departments") else d

    def refresh(self):
        try:
            a, b, cid, dept = self.filters()
        except ValueError as e:
            self.app.warn(str(e))
            return
        rep, thr = self.app.rep, safe_float(self.db.get("att_threshold"), 75)
        u = rep.units(a, b, class_id=cid, dept=dept or None)
        pp = rep.per_person(u)
        asc = self.sort_c.get() == "Lowest first"
        if len(pp):
            pp = pp.assign(_k=pp.pct.fillna(-1)).sort_values(["_k", "name"], ascending=[asc, True]).drop(columns="_k")
        self.pp = pp.reset_index(drop=True)
        self.table.fill([(r["name"], r["present"], r["scheduled"], "N/A" if pd.isna(r["pct"]) else f'{r["pct"]:.0f}%')
                         for _, r in self.pp.iterrows()], iids=list(self.pp.person_id) if len(pp) else None,
                        tags=[("bad" if (not pd.isna(r["pct"]) and r["pct"] < thr) else None) for _, r in self.pp.iterrows()])
        self.thr_lbl.configure(text=f"Red = below {thr:.0f}% (Settings). Counted per class-day.")
        present = int(u.result.isin(["Present", "Late"]).sum()) if len(u) else 0
        absent = int((u.result == "Absent").sum()) if len(u) else 0
        nodata = int((u.result == "No data").sum()) if len(u) else 0
        late = int((u.result == "Late").sum()) if len(u) else 0
        overall = rep.pct(present, absent, nodata)
        self.stat_lbl.configure(text=f"Present: {present}    Absent (confirmed): {absent}    Late: {late} "
                                     f"({'n/a' if not present else f'{100 * late / present:.0f}% of present'})    "
                                     f"No data: {nodata}    Overall: {'N/A' if overall is None else f'{overall}%'}")
        self.heat_c.master.grid() if self.view_c.get() == "Heatmap" else self.heat_c.master.grid_remove()
        try:
            self.draw(u, a, b, thr)
        except Exception as e:  # noqa
            log_exc("analytics draw")
            self.chart.empty(f"Could not draw this chart: {e}")

    # -- chart drawing --------------------------------------------------------------------------------------
    def draw(self, u, a, b, thr):
        if Figure is None:
            return
        rep, view, ch = self.app.rep, self.view_c.get(), self.chart
        if view == "Heatmap":
            return self.draw_heat(a, b)
        if u.empty:
            return ch.empty("No scheduled attendance in this range.\nAdd classes, enroll people and build a timetable.")
        ax = ch.axes()

        def bars(df, col, title, ycol="pct", horizontal=False):
            df = df.dropna(subset=[ycol])
            if df.empty:
                return ch.empty("No verified attendance data (attendance was not taken) in this range.")
            colors = [T["error"] if v < thr else T["accent"] for v in df[ycol]] if ycol == "pct" else T["accent"]
            if horizontal:
                ax.barh(df[col].astype(str), df[ycol], color=colors)
                ax.invert_yaxis()
            else:
                ax.bar(df[col].astype(str), df[ycol], color=colors, width=0.6)
                ax.tick_params(axis="x", rotation=30)
            if ycol == "pct":
                (ax.axvline if horizontal else ax.axhline)(thr, ls="--", color=T["warning"], lw=1)
                (ax.set_xlim if horizontal else ax.set_ylim)(0, 105)
            ax.set_title(title, fontsize=10)
            ch.draw()

        if view == "Daily attendance %":
            d = rep.daily_pct(u)
            if d.empty:
                return ch.empty("No verified attendance data in this range.")
            ax.plot(d.date, d.pct, marker="o", color=T["accent"], lw=2)
            ax.axhline(thr, ls="--", color=T["warning"], lw=1)
            ax.set_ylim(0, 105)
            ax.set_title("Daily attendance percentage", fontsize=10)
            step = max(1, len(d) // 10)
            ax.set_xticks(range(0, len(d), step))
            ax.set_xticklabels(list(d.date)[::step], rotation=35, ha="right")
            ch.draw()
        elif view in ("Weekly trend", "Monthly summary"):
            key = (lambda s: (datetime.strptime(s, "%Y-%m-%d") - timedelta(days=datetime.strptime(s, "%Y-%m-%d").weekday())).strftime("%Y-%m-%d")) \
                if view == "Weekly trend" else (lambda s: s[:7])
            g = u.assign(k=u.date.map(key))
            rows = []
            for k, x in g.groupby("k"):
                p = int(x.result.isin(["Present", "Late"]).sum())
                rows.append(dict(k=k, pct=rep.pct(p, int((x.result == "Absent").sum()), int((x.result == "No data").sum())),
                                 present=p))
            df = pd.DataFrame(rows)
            if view == "Weekly trend":
                df = df.dropna(subset=["pct"])
                if df.empty:
                    return ch.empty("No verified attendance data in this range.")
                ax.plot(df.k, df.pct, marker="o", color=T["accent2"], lw=2)
                ax.axhline(thr, ls="--", color=T["warning"], lw=1)
                ax.set_ylim(0, 105)
                ax.tick_params(axis="x", rotation=35)
                ax.set_title("Weekly attendance trend (week starting)", fontsize=10)
                ch.draw()
            else:
                bars(df, "k", "Monthly attendance summary (%)")
        elif view == "Class-wise":
            bars(rep.group_pct(u, "class_name"), "class_name", "Class-wise attendance (%)", horizontal=True)
        elif view == "Department-wise":
            bars(rep.group_pct(u.assign(department=u.department.replace("", "(none)")), "department"), "department",
                 "Department-wise attendance (%)", horizontal=True)
        elif view == "Session-wise":
            bars(rep.group_pct(u, "session_name"), "session_name", "Session-wise attendance (%)", horizontal=True)
        elif view == "Late attendance":
            late = u[u.result == "Late"].groupby("name").size().sort_values(ascending=False).head(10)
            if late.empty:
                return ch.empty("No late arrivals in this range.")
            ax.barh(late.index, late.values, color=T["warning"])
            ax.invert_yaxis()
            ax.set_title("Late arrivals (top 10 people)", fontsize=10)
            ax.xaxis.get_major_locator().set_params(integer=True)
            ch.draw()
        elif view == "Attendance % per person":
            df = self.pp.dropna(subset=["pct"]).head(30)
            bars(df, "name", f"Attendance % per person (showing {len(df)})", horizontal=True)
        elif view == "Most frequently present":
            df = self.pp.sort_values("present", ascending=False).head(10)
            if df.empty or df.present.max() == 0:
                return ch.empty("Nobody has been present in this range.")
            ax.barh(df.name, df.present, color=T["success"])
            ax.invert_yaxis()
            ax.set_title("Most frequently present (class-days)", fontsize=10)
            ch.draw()
        elif view == "Low attendance":
            df = self.pp.dropna(subset=["pct"])
            df = df[df.pct < thr].sort_values("pct").head(30)
            if df.empty:
                return ch.empty(f"Nobody is below {thr:.0f}% in this range.")
            bars(df, "name", f"People below {thr:.0f}%", horizontal=True)

    def draw_heat(self, a, b):
        from matplotlib.colors import LinearSegmentedColormap
        mode = self.HEAT[self.heat_c.get()]
        m, rows, cols, title = self.app.rep.heatmap(mode, a, b)
        if m.sum() == 0:
            return self.chart.empty("No check-ins in this range.")
        ax = self.chart.axes()
        im = ax.imshow(m, aspect="auto", cmap=LinearSegmentedColormap.from_list("t", [T["input"], T["accent"]]))
        ax.set_xticks(range(len(cols)))
        ax.set_xticklabels(cols, fontsize=7)
        ax.set_yticks(range(len(rows)))
        ax.set_yticklabels(rows, fontsize=8)
        ax.set_title(title, fontsize=10)
        if m.size <= 200:
            for (i, j), v in np.ndenumerate(m):
                if v:
                    ax.text(j, i, int(v), ha="center", va="center", fontsize=7, color=T["text"])
        cb = self.chart.fig.colorbar(im, ax=ax, fraction=0.03)
        cb.ax.tick_params(colors=T["muted"], labelsize=7)
        self.chart.draw()

    def open_report(self):
        pid = self.table.selected()
        if not pid:
            self.app.warn("Select a person in the table first.")
            return
        today = date.today()
        self.app.show_page("monthly", person_id=pid, year=today.year, month=today.month)

    def on_show(self):
        self.class_c.set_items([(r["id"], f'{r["code"]} - {r["name"]}') for r in self.db.list_classes()], "All classes")
        self.dept_c["values"] = ["All departments"] + self.db.departments()
        if not self.dept_c.get():
            self.dept_c.set("All departments")
        self.refresh()


# ----------------------------------------------------------------------------
class ClassesPage(Page):
    title = "Classes & Timetable"

    def build(self):
        self.nb = ttk.Notebook(self)
        self.nb.pack(fill="both", expand=True, padx=14, pady=14)
        self.tab_c = tk.Frame(self.nb, bg=T["card"])
        self.tab_t = tk.Frame(self.nb, bg=T["card"])
        self.nb.add(self.tab_c, text="  Classes  ")
        self.nb.add(self.tab_t, text="  Weekly timetable  ")
        self.nb.bind("<<NotebookTabChanged>>", lambda e: self.refresh_all())
        self.after_id, self.sel_tt, self.blocks = None, None, {}
        self.build_classes()
        self.build_timetable()

    # ======================= classes ==========================================================================
    def build_classes(self):
        p = self.tab_c
        f = tk.Frame(p, bg=T["card"])
        f.pack(fill="x", padx=10, pady=(10, 0))
        f.grid_columnconfigure((0, 1), weight=1)
        self.csearch = tk.StringVar()
        field_row(f, "Search name, code, subject or teacher", lambda q: entry(q, self.csearch), 0, 0, bg=T["card"])
        self.cdept = field_row(f, "Department", lambda q: ttk.Combobox(q, state="readonly"), 0, 1, bg=T["card"])
        self.csearch.trace_add("write", lambda *a: self.refresh_classes())
        self.cdept.bind("<<ComboboxSelected>>", lambda e: self.refresh_classes())
        bar = tk.Frame(p, bg=T["card"])
        bar.pack(fill="x", padx=10, pady=8)
        for text, kind, fn in [("Add class", "primary", lambda: self.class_form()), ("Edit", "secondary", self.edit_class),
                               ("Delete", "danger", self.delete_class), ("View / assign students", "secondary", self.students)]:
            Btn(bar, text, fn, kind).pack(side="left", padx=(0, 6))
        self.ccount = lbl(bar, "", "muted", bg=T["card"])
        self.ccount.pack(side="right")
        self.ctable = Table(p, [("name", "Class", 150), ("code", "Code", 80), ("subject", "Subject", 120),
                                ("teacher", "Teacher", 120), ("dept", "Department", 110), ("room", "Room", 70),
                                ("dur", "Minutes", 65, "center"), ("n", "Students", 65, "center")], height=14,
                            on_double=self.edit_class)
        self.ctable.pack(fill="both", expand=True, padx=10, pady=(0, 10))

    def refresh_classes(self):
        d = self.cdept.get()
        rows = self.db.list_classes(self.csearch.get().strip())
        if d and d != "All departments":
            rows = [r for r in rows if r["department"] == d]
        self.ctable.fill([(r["name"], r["code"], r["subject"], r["teacher"], r["department"], r["room"],
                           r["duration_min"], r["students"]) for r in rows], iids=[r["id"] for r in rows])
        self.ccount.configure(text=f"{len(rows)} classes")

    def class_form(self, cid=None):
        cur = self.db.get_class(cid)
        fields = [dict(key="name", label="Class name"), dict(key="code", label="Class code (unique)"),
                  dict(key="subject", label="Subject"), dict(key="teacher", label="Teacher name"),
                  dict(key="department", label="Department", kind="combo", values=self.db.departments()),
                  dict(key="room", label="Room number"), dict(key="duration_min", label="Class duration (minutes)")]
        init = dict(cur) if cur else {"duration_min": 60}

        def check(v):
            if not v["name"] or not v["code"]:
                return "Class name and code are required."
            d = safe_int(v["duration_min"], 0)
            if not 5 <= d <= 480:
                return "Duration must be a number of minutes between 5 and 480."
            clash = self.db.q1("SELECT id FROM classes WHERE lower(code)=lower(?)", (v["code"],))
            if clash and clash[0] != cid:
                return f"The class code '{v['code']}' is already used."
        res = ask_form(self.app, "Edit class" if cid else "Add class", fields, init, check)
        if res:
            res["duration_min"] = int(res["duration_min"])
            try:
                self.db.save_class(res, cid)
            except sqlite3.Error as e:
                self.app.error(f"Could not save the class: {e}")
                return
            self.refresh_all()
            self.app.toast("Class saved.", "success")

    def edit_class(self):
        s = self.ctable.selected()
        if s:
            self.class_form(int(s))
        else:
            self.app.warn("Select a class first.")

    def delete_class(self):
        s = self.ctable.selected()
        if not s:
            return self.app.warn("Select a class first.")
        c = self.db.get_class(int(s))
        n = self.db.scalar("SELECT COUNT(*) FROM timetable WHERE class_id=?", (c["id"],))
        if self.app.ask(f"Delete class '{c['name']}'?\n\nIts {n} timetable entr{'y' if n == 1 else 'ies'} and student "
                        f"assignments are removed. Existing attendance records are kept.", danger=True):
            self.db.delete_class(c["id"])
            self.refresh_all()
            self.app.toast("Class deleted.", "success")

    def students(self):
        s = self.ctable.selected()
        if not s:
            return self.app.warn("Select a class first.")
        cid = int(s)
        c = self.db.get_class(cid)
        dlg = tk.Toplevel(self.app)
        dlg.title(f"Students - {c['name']}")
        dlg.configure(bg=T["card"])
        dlg.transient(self.app)
        dlg.geometry(f"760x470+{self.app.winfo_rootx() + 80}+{self.app.winfo_rooty() + 50}")
        dlg.grid_columnconfigure((0, 2), weight=1)
        dlg.grid_rowconfigure(2, weight=1)
        lbl(dlg, f"{c['name']} ({c['code']})", "h2", bg=T["card"]).grid(row=0, column=0, columnspan=3, sticky="w", padx=14, pady=10)
        lbl(dlg, "In this class", "bold", bg=T["card"]).grid(row=1, column=0, sticky="w", padx=14)
        lbl(dlg, "Available people", "bold", bg=T["card"]).grid(row=1, column=2, sticky="w", padx=14)
        inn = Table(dlg, [("id", "ID", 70), ("name", "Name", 150)], height=12)
        inn.grid(row=2, column=0, sticky="nsew", padx=14, pady=4)
        out = Table(dlg, [("id", "ID", 70), ("name", "Name", 150)], height=12)
        out.grid(row=2, column=2, sticky="nsew", padx=14, pady=4)
        q = tk.StringVar()
        ttk.Entry(dlg, textvariable=q).grid(row=3, column=2, sticky="ew", padx=14, pady=4)
        mid = tk.Frame(dlg, bg=T["card"])
        mid.grid(row=2, column=1)

        def refill(*_):
            mem = {r["person_id"] for r in self.db.class_students(cid)}
            inn.fill([(r["person_id"], r["name"]) for r in self.db.class_students(cid)],
                     iids=[r["person_id"] for r in self.db.class_students(cid)])
            avail = [r for r in self.db.list_people(q.get().strip()) if r["person_id"] not in mem]
            out.fill([(r["person_id"], r["name"]) for r in avail], iids=[r["person_id"] for r in avail])
            self.refresh_classes()

        def add():
            if out.selected():
                self.db.enroll(cid, out.selected())
                refill()

        def rem():
            if inn.selected():
                self.db.unenroll(cid, inn.selected())
                refill()
        Btn(mid, "Add  >", add, "primary").pack(pady=4)
        Btn(mid, "<  Remove", rem, "secondary").pack(pady=4)
        q.trace_add("write", refill)
        Btn(dlg, "Close", dlg.destroy, "secondary").grid(row=4, column=2, sticky="e", padx=14, pady=10)
        refill()

    # ======================= timetable =====================================================================
    def build_timetable(self):
        p = self.tab_t
        bar = tk.Frame(p, bg=T["card"])
        bar.pack(fill="x", padx=10, pady=8)
        for text, kind, fn in [("Add entry", "primary", lambda: self.tt_form()), ("Edit", "secondary", self.edit_tt),
                               ("Delete", "danger", self.delete_tt), ("Start attendance", "success", self.start_att)]:
            Btn(bar, text, fn, kind).pack(side="left", padx=(0, 6))
        self.tt_class = IdCombo(bar, width=26)
        self.tt_class.pack(side="right")
        self.tt_class.bind("<<ComboboxSelected>>", lambda e: self.refresh_tt())
        lbl(bar, "Filter:", "muted", bg=T["card"]).pack(side="right", padx=6)
        legend = tk.Frame(p, bg=T["card"])
        legend.pack(fill="x", padx=12)
        for col, text in [(T["accent"], "Current class"), (T["warning"], "Next upcoming class"), (T["accent2"], "Selected")]:
            tk.Label(legend, text="  ", bg=col).pack(side="left")
            lbl(legend, text, "small", bg=T["card"]).pack(side="left", padx=(4, 14))
        self.tsf = ScrollFrame(p)
        self.tsf.pack(fill="both", expand=True, padx=8, pady=8)
        self.tsf.canvas.configure(bg=T["card"])
        self.tsf.body.configure(bg=T["card"])
        self.grid_frame = self.tsf.body
        for i in range(7):
            self.grid_frame.grid_columnconfigure(i, weight=1, uniform="day")

    def refresh_tt(self):
        for w in self.grid_frame.winfo_children():
            w.destroy()
        self.blocks = {}
        now = datetime.now()
        today, hm = now.weekday(), now.strftime("%H:%M")
        cf = self.tt_class.get_id()
        rows = [r for r in self.db.timetable() if not cf or r["class_id"] == cf]
        nxt = next((r["id"] for r in rows if r["day_of_week"] == today and r["start_time"] > hm), None)
        for d in range(7):
            h = tk.Label(self.grid_frame, text=DAYS[d], font=F["bold"], pady=6,
                         bg=T["accent"] if d == today else T["bg"], fg=T["on_accent"] if d == today else T["muted"])
            h.grid(row=0, column=d, sticky="ew", padx=3, pady=(0, 4))
            col = tk.Frame(self.grid_frame, bg=T["card"])
            col.grid(row=1, column=d, sticky="new", padx=3)
            col.grid_columnconfigure(0, weight=1)
            day_rows = [r for r in rows if r["day_of_week"] == d]
            if not day_rows:
                lbl(col, "-", "muted", bg=T["card"]).pack(pady=8)
            for r in day_rows:
                cur = d == today and r["start_time"] <= hm < r["end_time"]
                bg, fg = (T["accent"], T["on_accent"]) if cur else (T["input"], T["text"])
                border = T["warning"] if r["id"] == nxt else T["border"]
                b = tk.Frame(col, bg=bg, highlightbackground=border, highlightthickness=2 if r["id"] == nxt else 1,
                             cursor="hand2")
                b.pack(fill="x", pady=3)
                texts = [(f'{r["start_time"]} - {r["end_time"]}', F["bold"]), (r["class_name"], F["base"]),
                         (" | ".join(x for x in (r["teacher_eff"], r["room_eff"]) if x) or "", F["small"]),
                         (" | ".join(x for x in (r["session_name"], r["location_name"]) if x) or "", F["small"])]
                for t, fnt in texts:
                    if t:
                        tk.Label(b, text=t, bg=bg, fg=fg, font=fnt, anchor="w", wraplength=130, justify="left").pack(
                            fill="x", padx=6)
                self.blocks[r["id"]] = (b, bg)
                for w in [b] + list(b.winfo_children()):
                    w.bind("<Button-1>", lambda e, i=r["id"]: self.select_tt(i))
                    w.bind("<Double-1>", lambda e, i=r["id"]: (self.select_tt(i), self.edit_tt()))
        if self.sel_tt in self.blocks:
            self.select_tt(self.sel_tt)
        else:
            self.sel_tt = None

    def select_tt(self, tid):
        if self.sel_tt in self.blocks:
            try:
                b, _ = self.blocks[self.sel_tt]
                b.configure(highlightbackground=T["border"], highlightthickness=1)
            except tk.TclError:
                pass
        self.sel_tt = tid
        if tid in self.blocks:
            self.blocks[tid][0].configure(highlightbackground=T["accent2"], highlightthickness=3)

    def need_tt(self):
        if not self.sel_tt:
            self.app.warn("Click a timetable entry first.")
        return self.sel_tt

    def tt_form(self, tid=None):
        classes = self.db.list_classes()
        if not classes:
            return self.app.warn("Create a class first (Classes tab).")
        cur = self.db.timetable_entry(tid)
        fields = [dict(key="class_id", label="Class", kind="choice", values=[(c["id"], f'{c["code"]} - {c["name"]}') for c in classes]),
                  dict(key="day", label="Day of week", kind="choice", values=list(enumerate(DAYS))),
                  dict(key="start", label="Start time (HH:MM)"),
                  dict(key="end", label="End time (HH:MM) - leave empty to use the class duration"),
                  dict(key="room", label="Room (empty = class room)"), dict(key="teacher", label="Teacher (empty = class teacher)"),
                  dict(key="session_id", label="Attendance session", kind="choice", values=[(None, "(none)")] + [(s["id"], s["name"]) for s in self.db.list_named("sessions")]),
                  dict(key="location_id", label="Location", kind="choice", values=[(None, "(none)")] + [(s["id"], s["name"]) for s in self.db.list_named("locations")])]
        init = ({"class_id": cur["class_id"], "day": cur["day_of_week"], "start": cur["start_time"], "end": cur["end_time"],
                 "room": cur["room"], "teacher": cur["teacher"], "session_id": cur["session_id"],
                 "location_id": cur["location_id"]} if cur else
                {"day": datetime.now().weekday(), "start": "09:00", "session_id": safe_int(self.db.get("default_session"), 0) or None,
                 "location_id": safe_int(self.db.get("default_location"), 0) or None})

        def build(v):
            c = self.db.get_class(v["class_id"])
            s = parse_hm(v["start"])
            if not s:
                return None, "Start time must look like 09:30."
            e = parse_hm(v["end"]) if v["end"] else None
            if v["end"] and not e:
                return None, "End time must look like 10:30."
            if not e:
                m = hm_to_min(s) + (c["duration_min"] or 60)
                if m >= 24 * 60:
                    return None, "The class would run past midnight. Enter an end time."
                e = f"{m // 60:02d}:{m % 60:02d}"
            if e <= s:
                return None, "End time must be after the start time."
            return dict(class_id=v["class_id"], day_of_week=v["day"], start_time=s, end_time=e,
                        room=v["room"] or c["room"], teacher=v["teacher"] or c["teacher"], session_id=v["session_id"],
                        location_id=v["location_id"]), None

        def check(v):
            if v["class_id"] is None or v["day"] is None:
                return "Choose a class and a day."
            d, err = build(v)
            if err:
                return err
            conf = self.db.tt_conflicts(d, tid)
            return ("Scheduling conflict:\n- " + "\n- ".join(conf)) if conf else None
        res = ask_form(self.app, "Edit timetable entry" if tid else "Add timetable entry", fields, init, check, width=40)
        if res:
            d, _ = build(res)
            try:
                self.sel_tt = self.db.save_tt(d, tid)
            except sqlite3.Error as e:
                return self.app.error(f"Could not save: {e}")
            self.refresh_tt()
            self.app.toast("Timetable entry saved.", "success")

    def edit_tt(self):
        if self.need_tt():
            self.tt_form(self.sel_tt)

    def delete_tt(self):
        if not self.need_tt():
            return
        r = self.db.timetable_entry(self.sel_tt)
        if self.app.ask(f"Delete {r['class_name']} on {DAYS[r['day_of_week']]} {r['start_time']}-{r['end_time']}?", danger=True):
            self.db.delete_tt(self.sel_tt)
            self.sel_tt = None
            self.refresh_tt()

    def start_att(self):
        if self.need_tt():
            self.app.start_from_timetable(self.sel_tt)

    # ======================= shared ============================================================================
    def refresh_all(self):
        self.cdept["values"] = ["All departments"] + self.db.departments()
        if not self.cdept.get():
            self.cdept.set("All departments")
        self.tt_class.set_items([(r["id"], r["name"]) for r in self.db.list_classes()], "All classes")
        self.refresh_classes()
        self.refresh_tt()

    def goto(self, tab=0, **kw):
        self.nb.select(tab)

    def on_show(self):
        self.refresh_all()
        self._loop()

    def _loop(self):
        self.stop_loop()
        self.after_id = self.after(60000, lambda: (self.refresh_tt(), self._loop()))

    def stop_loop(self):
        if self.after_id:
            try:
                self.after_cancel(self.after_id)
            except tk.TclError:
                pass
            self.after_id = None

    def on_hide(self):
        self.stop_loop()


# ----------------------------------------------------------------------------
class MonthlyPage(Page):
    title = "Monthly Report"

    def build(self):
        self.report = None
        c = Card(self)
        c.pack(fill="x", padx=14, pady=(14, 6))
        f = tk.Frame(c, bg=T["card"])
        f.pack(fill="x", padx=8, pady=6)
        f.grid_columnconfigure((0, 1, 2, 3, 4), weight=1)
        bg = T["card"]
        self.class_c = field_row(f, "Class filter", lambda p: IdCombo(p), 0, 0, bg=bg)
        self.dept_c = field_row(f, "Department filter", lambda p: ttk.Combobox(p, state="readonly"), 0, 1, bg=bg)
        self.person_c = field_row(f, "Person", lambda p: IdCombo(p, width=30), 0, 2, bg=bg)
        self.month_c = field_row(f, "Month", lambda p: ttk.Combobox(p, values=list(calendar.month_name)[1:], state="readonly"), 0, 3, bg=bg)
        self.year_c = field_row(f, "Year", lambda p: ttk.Combobox(p, values=[str(y) for y in range(date.today().year - 6, date.today().year + 1)], state="readonly"), 0, 4, bg=bg)
        self.month_c.current(date.today().month - 1)
        self.year_c.set(str(date.today().year))
        self.class_c.bind("<<ComboboxSelected>>", lambda e: self.fill_people())
        self.dept_c.bind("<<ComboboxSelected>>", lambda e: self.fill_people())
        bar = tk.Frame(c, bg=T["card"])
        bar.pack(fill="x", padx=12, pady=(0, 10))
        Btn(bar, "Generate report", self.generate, "primary").pack(side="left", padx=(0, 6))
        self.b_pdf = Btn(bar, "Export PDF", lambda: self.export("pdf"), "secondary")
        self.b_xls = Btn(bar, "Export Excel", lambda: self.export("xlsx"), "secondary")
        self.b_pdf.pack(side="left", padx=(0, 6))
        self.b_xls.pack(side="left")

        self.head = Card(self)
        self.head.pack(fill="x", padx=14, pady=6)
        self.title_lbl = lbl(self.head, "Choose a person and press 'Generate report'.", "h2", bg=T["card"])
        self.title_lbl.pack(anchor="w", padx=14, pady=(10, 2))
        grid = tk.Frame(self.head, bg=T["card"])
        grid.pack(fill="x", padx=10, pady=(0, 4))
        self.k = {}
        for i, (key, text, col) in enumerate([("scheduled_days", "Scheduled days", T["text"]), ("present_days", "Present", T["success"]),
                                              ("absent_days", "Absent (confirmed)", T["error"]), ("late_days", "Late", T["warning"]),
                                              ("no_data_days", "No data", T["muted"]), ("percentage", "Attendance", T["accent"]),
                                              ("total_hours", "Total hours", T["accent2"]), ("avg_hours", "Avg / day", T["accent2"])]):
            cell = tk.Frame(grid, bg=T["card"])
            cell.grid(row=0, column=i, sticky="ew", padx=8, pady=4)
            grid.grid_columnconfigure(i, weight=1, uniform="k")
            lbl(cell, text, "small", bg=T["card"]).pack(anchor="w")
            v = lbl(cell, "-", "h2", bg=T["card"], wraplength=150, justify="left")
            v.configure(fg=col)
            v.pack(anchor="w")
            self.k[key] = v
        self.note = lbl(self.head, "", "small", bg=T["card"], wraplength=1000, justify="left")
        self.note.pack(anchor="w", padx=14, pady=(0, 10))

        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True, padx=14, pady=(6, 14))
        t1, t2 = tk.Frame(nb, bg=T["card"]), tk.Frame(nb, bg=T["card"])
        nb.add(t1, text="  Date-wise  ")
        nb.add(t2, text="  Session-wise  ")
        self.days = Table(t1, [("d", "Date", 95), ("w", "Day", 50), ("s", "Status", 90), ("c", "Classes", 220),
                               ("n", "Sessions", 65, "center"), ("i", "First in", 70), ("o", "Last out", 70), ("h", "Hours", 90)], height=9)
        self.days.pack(fill="both", expand=True, padx=6, pady=6)
        self.sess = Table(t2, [("d", "Date", 95), ("c", "Class", 160), ("s", "Session", 130), ("l", "Location", 110),
                               ("i", "Check-in", 75), ("o", "Check-out", 75), ("h", "Hours", 90), ("st", "Status", 70)], height=9)
        self.sess.pack(fill="both", expand=True, padx=6, pady=6)

    def fill_people(self):
        d = self.dept_c.get()
        rows = self.db.list_people("", "", "" if d in ("", "All departments") else d, self.class_c.get_id())
        self.person_c.set_items([(r["person_id"], f'{r["name"]} ({r["person_id"]})') for r in rows])

    def generate(self):
        pid = self.person_c.get_id()
        if not pid:
            return self.app.warn("Select a person first (adjust the class/department filters if the list is empty).")
        y, m = safe_int(self.year_c.get(), date.today().year), self.month_c.current() + 1
        try:
            rep = self.app.rep.monthly(pid, y, m)
        except Exception as e:  # noqa
            log_exc("monthly")
            self.db.alert("Database error", "Monthly report failed", str(e))
            return self.app.error(f"Could not build the report: {e}")
        if rep is None:
            return self.app.warn("That person no longer exists.")
        self.report = rep
        p, s = rep["person"], rep["summary"]
        self.title_lbl.configure(text=f"{p['name']} ({p['person_id']}) - {rep['classes']} - {rep['month_name']} {rep['year']}")
        for key, v in self.k.items():
            val = s[key]
            v.configure(text=("N/A" if val is None else f"{val}%") if key == "percentage" else val)
        notes = []
        if s["no_data_days"]:
            notes.append(f"{s['no_data_days']} scheduled day(s) have NO attendance data for the class, so they are not counted as absences"
                         + (" (except that the 'count no-data as absent' setting is ON)." if self.app.rep.count_nodata_as_absent() else "."))
        if s["extra_present"]:
            notes.append(f"{s['extra_present']} present day(s) were outside the timetable and are not part of the percentage.")
        if s["scheduled_days"] == 0:
            notes.append("No scheduled days found: enroll this person in a class that has timetable entries.")
        if s["missing_checkouts"]:
            notes.append(f"{s['missing_checkouts']} session(s) have no valid check-out, so their hours are not counted.")
        self.note.configure(text="  ".join(notes))
        self.days.fill([(r["date"], r["weekday"], r["status"], r["classes"], r["sessions"] or "", r["first_in"], r["last_out"],
                         fmt_duration(r["seconds"]) if r["seconds"] is not None else "Not available") for r in rep["rows"]],
                       tags=[{"Late": "late", "Absent": "bad", "No data": "muted", "Present": "good"}[r["status"]] for r in rep["rows"]])
        self.sess.fill([(r["date"], r["class_name"], r["session"], r["location"], r["check_in"], r["check_out"],
                         fmt_duration(r["seconds"]) if r["seconds"] is not None else "Not available", r["status"])
                        for r in rep["sessions"]], tags=["late" if r["status"] == "Late" else None for r in rep["sessions"]])

    def export(self, kind):
        if not self.report:
            return self.app.warn("Generate a report first.")
        rep = self.report
        name = f"{rep['person']['person_id']}_{rep['year']}-{calendar.month_name[rep['month']]}"
        path = filedialog.asksaveasfilename(parent=self.app, defaultextension=f".{kind}", initialdir=str(EXPORT_DIR),
                                            initialfile=f"{name}.{kind}",
                                            filetypes=[("PDF", "*.pdf")] if kind == "pdf" else [("Excel workbook", "*.xlsx")])
        if not path:
            return
        fn = self.app.rep.export_pdf if kind == "pdf" else self.app.rep.export_excel

        def done(_r, err):
            if err:
                self.app.error(f"Export failed: {err}")
            else:
                self.app.toast(f"Saved {Path(path).name}", "success")
        self.app.toast("Creating file...", "info")
        self.app.run_bg(lambda: fn(rep, path), done)

    def goto(self, person_id=None, year=None, month=None, **kw):
        self.class_c.set_id(None)
        self.dept_c.set("All departments")
        self.fill_people()
        if person_id:
            self.person_c.set_id(person_id)
        if year:
            self.year_c.set(str(year))
        if month:
            self.month_c.current(month - 1)
        if person_id:
            self.generate()

    def on_show(self):
        self.class_c.set_items([(r["id"], f'{r["code"]} - {r["name"]}') for r in self.db.list_classes()], "All classes")
        self.dept_c["values"] = ["All departments"] + self.db.departments()
        if not self.dept_c.get():
            self.dept_c.set("All departments")
        self.fill_people()


# ----------------------------------------------------------------------------
class NamedPanel(Card):
    """Add / rename / delete / default list for sessions or locations."""

    def __init__(self, parent, page, table, title, hint):
        super().__init__(parent)
        self.page, self.db, self.table_name, self.app = page, page.db, table, page.app
        lbl(self, title, "h2", bg=T["card"]).pack(anchor="w", padx=14, pady=(12, 0))
        lbl(self, hint, "small", bg=T["card"], wraplength=380, justify="left").pack(anchor="w", padx=14, pady=(0, 6))
        row = tk.Frame(self, bg=T["card"])
        row.pack(fill="x", padx=12)
        self.name = tk.StringVar()
        e = ttk.Entry(row, textvariable=self.name)
        e.pack(side="left", fill="x", expand=True)
        e.bind("<Return>", lambda ev: self.add())
        Btn(row, "Add", self.add, "primary").pack(side="left", padx=(6, 0))
        self.t = Table(self, [("n", "Name", 240), ("d", "Default", 80, "center")], height=10)
        self.t.pack(fill="both", expand=True, padx=12, pady=8)
        bar = tk.Frame(self, bg=T["card"])
        bar.pack(fill="x", padx=12, pady=(0, 12))
        for text, kind, fn in [("Rename", "secondary", self.rename), ("Delete", "danger", self.delete),
                               ("Set as default", "secondary", self.default)]:
            Btn(bar, text, fn, kind).pack(side="left", padx=(0, 6))

    def refresh(self):
        rows = self.db.list_named(self.table_name)
        self.t.fill([(r["name"], "Default" if r["is_default"] else "") for r in rows], iids=[r["id"] for r in rows],
                    tags=["good" if r["is_default"] else None for r in rows])

    def add(self):
        n = " ".join(self.name.get().split())
        if not n:
            return self.app.warn("Enter a name first.")
        try:
            self.db.add_named(self.table_name, n)
        except sqlite3.IntegrityError:
            return self.app.warn(f"'{n}' already exists.")
        self.name.set("")
        self.refresh()
        self.app.toast("Added.", "success")

    def sel(self):
        s = self.t.selected()
        if not s:
            self.app.warn("Select an item in the list first.")
        return int(s) if s else None

    def rename(self):
        i = self.sel()
        if not i:
            return
        cur = self.db.name_of(self.table_name, i)
        res = ask_form(self.app, "Rename", [dict(key="n", label="Name")], {"n": cur},
                       lambda v: None if v["n"] else "Name cannot be empty.")
        if res:
            try:
                self.db.rename_named(self.table_name, i, res["n"])
            except sqlite3.IntegrityError:
                return self.app.warn("That name already exists.")
            self.refresh()

    def delete(self):
        i = self.sel()
        if i and self.app.ask(f"Delete '{self.db.name_of(self.table_name, i)}'?\nExisting attendance records keep the "
                              f"name they were saved with.", danger=True):
            self.db.delete_named(self.table_name, i)
            key = "default_session" if self.table_name == "sessions" else "default_location"
            if safe_int(self.db.get(key), 0) == i:
                self.db.set(key, "")
            self.refresh()

    def default(self):
        i = self.sel()
        if i:
            self.db.set_default_named(self.table_name, i)
            if "live" in self.app.pages:
                self.app.pages["live"].defaults_applied = False
            self.refresh()
            self.app.toast("Default updated.", "success")


class SessionsPage(Page):
    title = "Sessions & Locations"

    def build(self):
        self.grid_columnconfigure((0, 1), weight=1, uniform="s")
        self.grid_rowconfigure(0, weight=1)
        self.sp = NamedPanel(self, self, "sessions", "Sessions", "For example: Morning Lecture, Afternoon Lab, Practical Class, Training Session.")
        self.sp.grid(row=0, column=0, sticky="nsew", padx=(14, 7), pady=14)
        self.lp = NamedPanel(self, self, "locations", "Locations", "For example: Room 101, Main Lab, Auditorium, Gate 1.")
        self.lp.grid(row=0, column=1, sticky="nsew", padx=(7, 14), pady=14)

    def on_show(self):
        self.sp.refresh()
        self.lp.refresh()


# ----------------------------------------------------------------------------
class AlertsPage(Page):
    title = "Alerts & Notifications"
    TAGS = {"Unknown face": "late", "Camera error": "bad", "Database error": "bad", "Model error": "bad",
            "Notification error": "bad", "Duplicate attendance": "muted", "Failed recognition": "late"}

    def build(self):
        self.after_id = None
        self.v = {"search": tk.StringVar(), "date": tk.StringVar()}
        c = Card(self)
        c.pack(fill="both", expand=True, padx=14, pady=14)
        f = tk.Frame(c, bg=T["card"])
        f.pack(fill="x", padx=10, pady=(10, 0))
        f.grid_columnconfigure((0, 1, 2), weight=1)
        field_row(f, "Search message", lambda p: entry(p, self.v["search"]), 0, 0, bg=T["card"])
        field_row(f, "Date (YYYY-MM-DD)", lambda p: entry(p, self.v["date"]), 0, 1, bg=T["card"])
        self.type_c = field_row(f, "Alert type", lambda p: ttk.Combobox(p, values=["All types"] + ALERT_TYPES, state="readonly"), 0, 2, bg=T["card"])
        self.type_c.set("All types")
        for var in self.v.values():
            var.trace_add("write", lambda *a: self.refresh())
        self.type_c.bind("<<ComboboxSelected>>", lambda e: self.refresh())
        bar = self.toolbar(c)
        for text, kind, fn in [("View details", "secondary", self.details), ("Clear filters", "ghost", self.clear),
                               ("Clear alerts", "danger", self.clear_alerts)]:
            Btn(bar, text, fn, kind).pack(side="left", padx=(0, 6))
        self.count = lbl(bar, "", "muted", bg=T["card"])
        self.count.pack(side="right")
        self.table = Table(c, [("t", "Time", 140), ("ty", "Type", 150), ("m", "Message", 520)], height=14, on_double=self.details)
        self.table.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        self.rows = []

    def query(self):
        sql, pr = "SELECT * FROM alerts WHERE 1=1", []
        if self.v["search"].get().strip():
            sql += " AND (message LIKE ? OR details LIKE ?)"
            pr += [f'%{self.v["search"].get().strip()}%'] * 2
        d = self.v["date"].get().strip()
        if d:
            if not parse_date(d):
                return None, None
            sql += " AND ts LIKE ?"
            pr.append(d + "%")
        if self.type_c.get() not in ("", "All types"):
            sql += " AND type=?"
            pr.append(self.type_c.get())
        return sql + " ORDER BY id DESC LIMIT 2000", pr

    def refresh(self):
        sql, pr = self.query()
        if sql is None:
            self.count.configure(text="Invalid date (use YYYY-MM-DD)", fg=T["error"])
            return
        self.rows = self.db.q(sql, pr)
        self.table.fill([(r["ts"], r["type"], r["message"]) for r in self.rows], iids=[r["id"] for r in self.rows],
                        tags=[self.TAGS.get(r["type"]) for r in self.rows])
        self.count.configure(text=f"{len(self.rows)} alerts", fg=T["muted"])

    def clear(self):
        self.v["search"].set("")
        self.v["date"].set("")
        self.type_c.set("All types")
        self.refresh()

    def details(self):
        s = self.table.selected()
        if not s:
            return self.app.warn("Select an alert first.")
        r = self.db.q1("SELECT * FROM alerts WHERE id=?", (int(s),))
        show_info_dialog(self.app, "Alert details", [("Time", r["ts"]), ("Type", r["type"]), ("Message", r["message"]),
                                                     ("Details", r["details"] or "No further details")])

    def clear_alerts(self):
        if not self.rows:
            return self.app.warn("There are no alerts to clear with the current filters.")
        if self.app.ask(f"Permanently delete {len(self.rows)} alert(s) shown in the list?", danger=True):
            with self.db.lock:
                self.db.conn.executemany("DELETE FROM alerts WHERE id=?", [(r["id"],) for r in self.rows])
                self.db.conn.commit()
            self.refresh()

    def on_show(self):
        self.refresh()
        self._loop()

    def _loop(self):
        self.on_hide()
        self.after_id = self.after(5000, lambda: (self.refresh(), self._loop()))

    def on_hide(self):
        if self.after_id:
            try:
                self.after_cancel(self.after_id)
            except tk.TclError:
                pass
            self.after_id = None


# ----------------------------------------------------------------------------
class NotificationsPage(Page):
    title = "Email & WhatsApp"

    def build(self):
        self.ns = self.app.notif
        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True, padx=14, pady=14)
        self.tabs = {}
        for key, text in [("email", "  Email (SMTP)  "), ("wa", "  WhatsApp (Twilio)  "), ("sum", "  Daily absentee summary  "),
                          ("par", "  Parent / guardian  "), ("log", "  Notification log  ")]:
            sf = ScrollFrame(nb)
            nb.add(sf, text=text)
            sf.canvas.configure(bg=T["card"])
            sf.body.configure(bg=T["card"])
            self.tabs[key] = sf.body
        self.build_email(self.tabs["email"])
        self.build_wa(self.tabs["wa"])
        self.build_summary(self.tabs["sum"])
        self.build_parent(self.tabs["par"])
        self.build_log(self.tabs["log"])

    # -- shared helpers -----------------------------------------------------------------------------------
    def grid2(self, parent, cols=2):
        g = tk.Frame(parent, bg=T["card"])
        g.pack(fill="x", padx=14, pady=4)
        g.grid_columnconfigure(tuple(range(cols)), weight=1, uniform="g")
        return g

    def note(self, parent, text, kind="small"):
        lbl(parent, text, kind, bg=T["card"], wraplength=900, justify="left").pack(anchor="w", padx=16, pady=4)

    def send(self, channel, recipient, subject, body, key, label="notification"):
        """Common send path: validates, de-duplicates, confirms, then sends in a background thread."""
        if not recipient:
            return self.app.warn("There is no recipient. Enter one first.")
        if not body.strip():
            return self.app.warn("The message is empty.")
        if channel == "WhatsApp" and not normalise_phone(recipient, self.db.get("default_cc")):
            return self.app.warn("The WhatsApp recipient must be an international number such as +919876543210 "
                                 "(or set a default country code in Settings).")
        if channel == "Email" and not EMAIL_RE.match(recipient):
            return self.app.warn("The recipient is not a valid email address.")
        if key and self.ns.already_sent(key):
            if not self.app.ask("This exact notification was already sent successfully.\n\nSend it again?"):
                return
            key = f"{key}#resend{int(time.time())}"
        if not self.app.ask(f"Send this {label} via {channel} to {recipient}?"):
            return
        self.app.toast("Sending...", "info")

        def done(res, err):
            ok, msg = (False, str(err)) if err else res
            (self.app.info if ok else self.app.warn)(msg)
            self.refresh_log()
        self.app.run_bg(lambda: self.ns.deliver(channel, recipient, subject, body, key), done)

    def cred_state(self, label_widget, name):
        _, src = CredentialStore.get(name)
        label_widget.configure(text=f"Source: {src}")

    # -- email ---------------------------------------------------------------------------------------------
    def build_email(self, p):
        c = tk.Frame(p, bg=T["card"])
        c.pack(fill="both", expand=True, padx=6, pady=6)
        lbl(c, "SMTP email settings", "h2", bg=T["card"]).pack(anchor="w", padx=14, pady=(10, 0))
        self.note(c, "Gmail, Outlook and most providers need an APP PASSWORD (not your normal password) with 2-step "
                     "verification turned on. Typical: smtp.gmail.com, port 587, STARTTLS. Or set the environment variable "
                     "ATTENDANCE_SMTP_PASSWORD. The password is never saved in the database.")
        g = self.grid2(c)
        self.e = {k: tk.StringVar(value=self.db.get_ns(k)) for k in ("smtp_host", "smtp_port", "smtp_user", "email_recipient")}
        self.e_pwd, self.e_keep = tk.StringVar(), tk.BooleanVar()
        field_row(g, "SMTP server", lambda q: entry(q, self.e["smtp_host"]), 0, 0, bg=T["card"])
        field_row(g, "Port", lambda q: entry(q, self.e["smtp_port"]), 0, 1, bg=T["card"])
        field_row(g, "Sender email / login", lambda q: entry(q, self.e["smtp_user"]), 1, 0, bg=T["card"])
        self.e_sec = field_row(g, "Security", lambda q: ttk.Combobox(q, values=["STARTTLS", "SSL", "None"], state="readonly"), 1, 1, bg=T["card"])
        self.e_sec.set(self.db.get_ns("smtp_security") or "STARTTLS")
        field_row(g, "Password / app password", lambda q: entry(q, self.e_pwd, show="*"), 2, 0, bg=T["card"])
        field_row(g, "Recipient email", lambda q: entry(q, self.e["email_recipient"]), 2, 1, bg=T["card"])
        row = tk.Frame(c, bg=T["card"])
        row.pack(fill="x", padx=14)
        ttk.Checkbutton(row, text="Save password in the OS keyring (needs the 'keyring' package)", variable=self.e_keep,
                        style="Card.TCheckbutton").pack(side="left")
        self.e_src = lbl(row, "", "small", bg=T["card"])
        self.e_src.pack(side="right")
        bar = tk.Frame(c, bg=T["card"])
        bar.pack(fill="x", padx=14, pady=8)
        for t, k, f in [("Save settings", "primary", self.save_email), ("Test connection", "secondary", self.test_email_conn),
                        ("Send test email", "secondary", self.test_email)]:
            Btn(bar, t, f, k).pack(side="left", padx=(0, 6))
        self.e_status = lbl(c, "Connection status: not tested", "muted", bg=T["card"], wraplength=800, justify="left")
        self.e_status.pack(anchor="w", padx=16)
        lbl(c, "Compose and preview", "h2", bg=T["card"]).pack(anchor="w", padx=14, pady=(12, 0))
        self.e_subj = tk.StringVar(value="Attendance notification")
        g2 = self.grid2(c, 1)
        field_row(g2, "Subject", lambda q: entry(q, self.e_subj), 0, 0, bg=T["card"])
        self.e_body = text_box(c, height=7, readonly=False)
        self.e_body.pack(fill="x", padx=20, pady=4)
        Btn(c, "Send notification", self.send_email_msg, "success").pack(anchor="w", padx=20, pady=(6, 14))
        self.cred_state(self.e_src, "smtp_password")

    def save_email(self):
        port = safe_int(self.e["smtp_port"].get(), 0)
        if not 1 <= port <= 65535:
            return self.app.warn("The port must be a number between 1 and 65535.")
        for k, v in self.e.items():
            self.db.set_ns(k, v.get().strip())
        self.db.set_ns("smtp_security", self.e_sec.get())
        if self.e_pwd.get():
            msg = CredentialStore.set("smtp_password", self.e_pwd.get(), self.e_keep.get())
            self.e_pwd.set("")
            self.app.toast("Email settings saved. " + msg, "success")
        else:
            self.app.toast("Email settings saved.", "success")
        self.cred_state(self.e_src, "smtp_password")

    def test_email_conn(self):
        self.save_email()
        self.e_status.configure(text="Connection status: testing...", fg=T["muted"])

        def done(res, err):
            ok, msg = (False, str(err)) if err else res
            self.e_status.configure(text=f"Connection status: {msg}", fg=T["success"] if ok else T["error"])
            if not ok:
                self.db.alert("Notification error", "SMTP connection test failed", msg)
        self.app.run_bg(self.ns.test_smtp, done)

    def test_email(self):
        self.save_email()
        to = self.e["email_recipient"].get().strip()
        self.send("Email", to, "Test email from " + APP_NAME, f"This is a test email from {APP_NAME} sent at "
                  f"{now_str()}.\n\nIf you can read this, the SMTP server accepted the message.", None, "test email")

    def send_email_msg(self):
        self.save_email()
        self.send("Email", self.e["email_recipient"].get().strip(), self.e_subj.get().strip() or "Attendance notification",
                  self.e_body.get("1.0", "end").strip(), None, "email")

    # -- whatsapp ------------------------------------------------------------------------------------------
    def build_wa(self, p):
        c = tk.Frame(p, bg=T["card"])
        c.pack(fill="both", expand=True, padx=6, pady=6)
        lbl(c, "Twilio WhatsApp settings", "h2", bg=T["card"]).pack(anchor="w", padx=14, pady=(10, 0))
        self.note(c, "Twilio WhatsApp needs a WhatsApp-enabled sender: either the Twilio Sandbox (the recipient must first "
                     "send the join code to the sandbox number) or an approved WhatsApp Business sender. Business-initiated "
                     "messages outside the 24-hour conversation window must use a template approved by WhatsApp, so a "
                     "free-form message can be rejected. Credentials may also come from TWILIO_ACCOUNT_SID and "
                     "TWILIO_AUTH_TOKEN environment variables. The Auth Token is never saved in the database.")
        g = self.grid2(c)
        self.w = {k: tk.StringVar(value=self.db.get_ns(k)) for k in ("twilio_sid", "twilio_from", "whatsapp_recipient")}
        self.w_tok, self.w_keep = tk.StringVar(), tk.BooleanVar()
        field_row(g, "Account SID", lambda q: entry(q, self.w["twilio_sid"]), 0, 0, bg=T["card"])
        field_row(g, "Auth Token", lambda q: entry(q, self.w_tok, show="*"), 0, 1, bg=T["card"])
        field_row(g, "WhatsApp sender (e.g. +14155238886)", lambda q: entry(q, self.w["twilio_from"]), 1, 0, bg=T["card"])
        field_row(g, "Recipient WhatsApp number (+country code)", lambda q: entry(q, self.w["whatsapp_recipient"]), 1, 1, bg=T["card"])
        row = tk.Frame(c, bg=T["card"])
        row.pack(fill="x", padx=14)
        ttk.Checkbutton(row, text="Save Auth Token in the OS keyring (needs the 'keyring' package)", variable=self.w_keep,
                        style="Card.TCheckbutton").pack(side="left")
        self.w_src = lbl(row, "", "small", bg=T["card"])
        self.w_src.pack(side="right")
        bar = tk.Frame(c, bg=T["card"])
        bar.pack(fill="x", padx=14, pady=8)
        for t, k, f in [("Save settings", "primary", self.save_wa), ("Test connection", "secondary", self.test_wa_conn),
                        ("Send test message", "secondary", self.test_wa)]:
            Btn(bar, t, f, k).pack(side="left", padx=(0, 6))
        self.w_status = lbl(c, "Connection status: not tested", "muted", bg=T["card"], wraplength=800, justify="left")
        self.w_status.pack(anchor="w", padx=16)
        lbl(c, "Compose and preview", "h2", bg=T["card"]).pack(anchor="w", padx=14, pady=(12, 0))
        self.w_body = text_box(c, height=6, readonly=False)
        self.w_body.pack(fill="x", padx=20, pady=4)
        Btn(c, "Send message", self.send_wa_msg, "success").pack(anchor="w", padx=20, pady=(6, 14))
        self.cred_state(self.w_src, "twilio_token")

    def save_wa(self):
        for k, v in self.w.items():
            self.db.set_ns(k, v.get().strip())
        if self.w_tok.get():
            msg = CredentialStore.set("twilio_token", self.w_tok.get(), self.w_keep.get())
            self.w_tok.set("")
            self.app.toast("WhatsApp settings saved. " + msg, "success")
        else:
            self.app.toast("WhatsApp settings saved.", "success")
        self.cred_state(self.w_src, "twilio_token")

    def test_wa_conn(self):
        self.save_wa()
        self.w_status.configure(text="Connection status: testing...", fg=T["muted"])

        def done(res, err):
            ok, msg = (False, str(err)) if err else res
            self.w_status.configure(text=f"Connection status: {msg}", fg=T["success"] if ok else T["error"])
            if not ok:
                self.db.alert("Notification error", "Twilio connection test failed", msg)
        self.app.run_bg(self.ns.test_twilio, done)

    def test_wa(self):
        self.save_wa()
        self.send("WhatsApp", self.w["whatsapp_recipient"].get().strip(), "Test message",
                  f"Test message from {APP_NAME} at {now_str()}.", None, "test message")

    def send_wa_msg(self):
        self.save_wa()
        self.send("WhatsApp", self.w["whatsapp_recipient"].get().strip(), "WhatsApp message",
                  self.w_body.get("1.0", "end").strip(), None, "message")

    # -- daily absentee summary --------------------------------------------------------------------------------
    def build_summary(self, p):
        c = tk.Frame(p, bg=T["card"])
        c.pack(fill="both", expand=True, padx=6, pady=6)
        lbl(c, "Daily absentee summary", "h2", bg=T["card"]).pack(anchor="w", padx=14, pady=(10, 0))
        self.note(c, "Nothing is sent automatically unless BOTH boxes below are ticked. Automatic sending only works while "
                     "this application is running. Classes where nobody has attendance recorded are reported as 'not "
                     "recorded' instead of listing everyone as absent.")
        self.sv = {k: tk.StringVar(value=self.db.get_ns(k)) for k in ("summary_time", "summary_recipient")}
        self.s_on, self.s_auto = tk.BooleanVar(value=self.db.get_ns("summary_enabled") == "1"), tk.BooleanVar(value=self.db.get_ns("summary_auto") == "1")
        self.s_day = tk.StringVar(value=str(date.today()))
        row = tk.Frame(c, bg=T["card"])
        row.pack(fill="x", padx=14)
        ttk.Checkbutton(row, text="Enable daily summary", variable=self.s_on, style="Card.TCheckbutton").pack(side="left", padx=(0, 16))
        ttk.Checkbutton(row, text="Send automatically at the time below", variable=self.s_auto, style="Card.TCheckbutton").pack(side="left")
        g = self.grid2(c, 3)
        self.s_chan = field_row(g, "Channel", lambda q: ttk.Combobox(q, values=["Email", "WhatsApp"], state="readonly"), 0, 0, bg=T["card"])
        self.s_chan.set(self.db.get_ns("summary_channel") or "Email")
        field_row(g, "Recipient (email or WhatsApp number)", lambda q: entry(q, self.sv["summary_recipient"]), 0, 1, bg=T["card"])
        field_row(g, "Send time (HH:MM)", lambda q: entry(q, self.sv["summary_time"]), 0, 2, bg=T["card"])
        self.s_scope = field_row(g, "Class / department", lambda q: IdCombo(q, width=30), 1, 0, 2, bg=T["card"])
        field_row(g, "Date for preview / manual send", lambda q: entry(q, self.s_day), 1, 2, bg=T["card"])
        bar = tk.Frame(c, bg=T["card"])
        bar.pack(fill="x", padx=14, pady=8)
        for t, k, f in [("Save settings", "primary", self.save_summary), ("Preview", "secondary", self.preview_summary),
                        ("Send now", "success", self.send_summary)]:
            Btn(bar, t, f, k).pack(side="left", padx=(0, 6))
        self.s_text = text_box(c, height=12)
        self.s_text.pack(fill="x", padx=20, pady=(4, 14))

    def scope_items(self):
        items = [("All", "All classes")]
        items += [(("class", r["id"]), f'Class: {r["code"]} - {r["name"]}') for r in self.db.list_classes()]
        items += [(("dept", d), f"Department: {d}") for d in self.db.departments()]
        return items

    def scope_key(self):
        v = self.s_scope.get_id()
        return v if v is not None else "All"

    def save_summary(self):
        if not parse_hm(self.sv["summary_time"].get()):
            return self.app.warn("The send time must look like 17:00.")
        self.db.set_ns("summary_time", parse_hm(self.sv["summary_time"].get()))
        self.db.set_ns("summary_recipient", self.sv["summary_recipient"].get().strip())
        self.db.set_ns("summary_channel", self.s_chan.get())
        self.db.set_ns("summary_enabled", "1" if self.s_on.get() else "0")
        self.db.set_ns("summary_auto", "1" if self.s_auto.get() else "0")
        sc = self.scope_key()
        self.db.set_ns("summary_scope", "All" if sc == "All" else f"{sc[0]}:{sc[1]}")
        self.app.toast("Summary settings saved.", "success")

    def summary_text(self):
        d = parse_date(self.s_day.get())
        if not d:
            self.app.warn("Enter a valid date (YYYY-MM-DD).")
            return None, None
        txt = self.app.rep.format_absentee(d, self.app.rep.absentee_summary(d, self.scope_key()))
        set_text(self.s_text, txt)
        return d, txt

    def preview_summary(self):
        self.summary_text()

    def send_summary(self):
        d, txt = self.summary_text()
        if not txt:
            return
        sc = self.scope_key()
        key = f"summary:{d}:{sc if sc == 'All' else sc[0] + str(sc[1])}:{self.s_chan.get()}:{self.sv['summary_recipient'].get().strip()}"
        self.send(self.s_chan.get(), self.sv["summary_recipient"].get().strip(), f"Attendance summary {d}", txt, key, "daily summary")

    # -- parent / guardian -------------------------------------------------------------------------------------
    def build_parent(self, p):
        c = tk.Frame(p, bg=T["card"])
        c.pack(fill="both", expand=True, padx=6, pady=6)
        lbl(c, "Parent / guardian notification", "h2", bg=T["card"]).pack(anchor="w", padx=14, pady=(10, 0))
        self.note(c, "Only people with a guardian email or contact number can be selected. You always see a preview and "
                     "must confirm before anything is sent. Enter the PIN if one is set in Settings.")
        g = self.grid2(c, 3)
        self.p_person = field_row(g, "Student", lambda q: IdCombo(q, width=34), 0, 0, 2, bg=T["card"])
        self.p_day = tk.StringVar(value=str(date.today()))
        field_row(g, "Date", lambda q: entry(q, self.p_day), 0, 2, bg=T["card"])
        self.p_chan = field_row(g, "Channel", lambda q: ttk.Combobox(q, values=["Email", "WhatsApp"], state="readonly"), 1, 0, bg=T["card"])
        self.p_chan.set(self.db.get_ns("parent_channel") or "Email")
        self.p_to = lbl(c, "", "small", bg=T["card"])
        self.p_to.pack(anchor="w", padx=16)
        bar = tk.Frame(c, bg=T["card"])
        bar.pack(fill="x", padx=14, pady=8)
        Btn(bar, "Preview message", self.preview_parent, "secondary").pack(side="left", padx=(0, 6))
        Btn(bar, "Send to guardian", self.send_parent, "success").pack(side="left")
        self.p_text = text_box(c, height=8)
        self.p_text.pack(fill="x", padx=20, pady=(4, 14))

    def parent_msg(self):
        pid, d = self.p_person.get_id(), parse_date(self.p_day.get())
        if not pid:
            return self.app.warn("Select a student (only students with guardian contact details are listed)."), None
        if not d:
            return self.app.warn("Enter a valid date (YYYY-MM-DD)."), None
        txt = self.app.rep.parent_message(pid, d)
        set_text(self.p_text, txt)
        g = self.db.get_person(pid)
        to = g["g_email"] if self.p_chan.get() == "Email" else g["g_phone"]
        self.p_to.configure(text=f"Recipient: {to or 'none on file for this channel'}")
        return to, txt

    def preview_parent(self):
        self.parent_msg()

    def send_parent(self):
        to, txt = self.parent_msg()
        if not txt:
            return
        if not to:
            return self.app.warn("This guardian has no contact on file for the selected channel.")
        if not self.app.require_pin("send a parent notification"):
            return
        self.db.set_ns("parent_channel", self.p_chan.get())
        d = parse_date(self.p_day.get())
        key = f"parent:{self.p_person.get_id()}:{d}:{self.p_chan.get()}"
        self.send(self.p_chan.get(), to, f"Attendance update {d}", txt, key, "parent notification")

    # -- log -------------------------------------------------------------------------------------------------------
    def build_log(self, p):
        c = tk.Frame(p, bg=T["card"])
        c.pack(fill="both", expand=True, padx=6, pady=6)
        self.note(c, "'accepted' means the SMTP server or Twilio accepted the message. It is NOT proof of delivery. For "
                     "WhatsApp, select a row and press 'Check delivery status' to ask Twilio for the real status "
                     "(delivered / read / undelivered / failed). Email delivery cannot be confirmed through SMTP.")
        bar = tk.Frame(c, bg=T["card"])
        bar.pack(fill="x", padx=14, pady=4)
        Btn(bar, "Refresh", self.refresh_log, "secondary").pack(side="left", padx=(0, 6))
        Btn(bar, "Check delivery status", self.check_status, "primary").pack(side="left")
        self.log_t = Table(c, [("t", "Time", 130), ("c", "Channel", 75), ("r", "Recipient", 170), ("s", "Subject", 190),
                               ("st", "Status", 90), ("e", "Error / info", 300)], height=14)
        self.log_t.pack(fill="both", expand=True, padx=14, pady=(4, 14))

    def refresh_log(self):
        rows = self.db.q("SELECT * FROM notification_logs ORDER BY id DESC LIMIT 300")
        self.log_t.fill([(r["ts"], r["channel"], r["recipient"], r["subject"], r["status"], r["error"] or "") for r in rows],
                        iids=[r["id"] for r in rows],
                        tags=["bad" if r["status"] in ("failed", "undelivered") else "good" if r["status"] in ("delivered", "read") else None for r in rows])

    def check_status(self):
        s = self.log_t.selected()
        if not s:
            return self.app.warn("Select a WhatsApp row in the log first.")

        def done(res, err):
            ok, msg = (False, str(err)) if err else res
            (self.app.info if ok else self.app.warn)(msg)
            self.refresh_log()
        self.app.run_bg(lambda: self.ns.check_status(int(s)), done)

    def on_show(self):
        self.s_scope.set_items(self.scope_items())
        saved = self.db.get_ns("summary_scope")
        if saved and saved != "All" and ":" in saved:
            k, v = saved.split(":", 1)
            self.s_scope.set_id((k, int(v) if k == "class" else v))
        people = [r for r in self.db.list_people() if (self.db.get_person(r["person_id"])["g_email"] or self.db.get_person(r["person_id"])["g_phone"])]
        self.p_person.set_items([(r["person_id"], f'{r["name"]} ({r["person_id"]})') for r in people])
        self.cred_state(self.e_src, "smtp_password")
        self.cred_state(self.w_src, "twilio_token")
        self.refresh_log()


# ----------------------------------------------------------------------------
class SettingsPage(Page):
    title = "Settings"

    def build(self):
        top = Card(self)
        top.pack(fill="x", padx=14, pady=(14, 6))
        row = tk.Frame(top, bg=T["card"])
        row.pack(fill="x", padx=12, pady=8)
        Btn(row, "Save settings", self.save, "primary").pack(side="left", padx=(0, 6))
        Btn(row, "Reload saved values", self.load, "secondary").pack(side="left", padx=(0, 6))
        Btn(row, "Open notification settings", lambda: self.app.show_page("notifications"), "secondary").pack(side="left")
        sf = ScrollFrame(self)
        sf.pack(fill="both", expand=True, padx=14, pady=(0, 14))
        b = sf.body
        b.grid_columnconfigure((0, 1), weight=1, uniform="s")
        self.v = {k: tk.StringVar() for k in ("min_face", "stable_frames", "cooldown_sec", "late_grace", "checkout_min_minutes",
                                              "att_threshold", "org_name", "report_footer", "default_cc")}
        self.flags = {k: tk.BooleanVar() for k in ("motion_check", "auto_mark", "manual_confirm", "report_signature", "count_nodata_absent")}
        bg = T["card"]

        c1 = self.section(b, "Face recognition", row=0, column=0, sticky="nsew", padx=(0, 6), pady=6)
        self.thr = tk.DoubleVar()
        r = tk.Frame(c1, bg=bg)
        r.pack(fill="x", padx=14, pady=4)
        lbl(r, "Similarity threshold (higher = stricter)", "small", bg=bg).pack(anchor="w")
        self.thr_lbl = lbl(r, "", "bold", bg=bg)
        self.thr_lbl.pack(anchor="e")
        ttk.Scale(r, from_=0.20, to=0.80, variable=self.thr, command=lambda v: self.thr_lbl.configure(text=f"{float(v):.3f}")).pack(fill="x")
        g = tk.Frame(c1, bg=bg)
        g.pack(fill="x", padx=8)
        g.grid_columnconfigure((0, 1), weight=1)
        field_row(g, "Minimum face size (pixels)", lambda q: ttk.Spinbox(q, from_=40, to=300, textvariable=self.v["min_face"]), 0, 0, bg=bg)
        field_row(g, "Frames to confirm a face", lambda q: ttk.Spinbox(q, from_=1, to=15, textvariable=self.v["stable_frames"]), 0, 1, bg=bg)
        field_row(g, "Cooldown per person (seconds)", lambda q: ttk.Spinbox(q, from_=2, to=300, textvariable=self.v["cooldown_sec"]), 1, 0, bg=bg)
        ttk.Checkbutton(c1, text="Require face movement (motion heuristic)", variable=self.flags["motion_check"], style="Card.TCheckbutton").pack(anchor="w", padx=14, pady=(6, 0))
        lbl(c1, "Motion checking only notices movement inside the face box. A video or a moving photo also moves, so this "
                "is NOT secure liveness or anti-spoofing.", "small", bg=bg, wraplength=420, justify="left").pack(anchor="w", padx=14, pady=(0, 12))

        c2 = self.section(b, "Camera and models", row=0, column=1, sticky="nsew", padx=(6, 0), pady=6)
        g = tk.Frame(c2, bg=bg)
        g.pack(fill="x", padx=8)
        g.grid_columnconfigure((0, 1), weight=1)
        self.cam_c = field_row(g, "Camera index", lambda q: ttk.Combobox(q, values=[str(i) for i in range(6)], state="readonly"), 0, 0, bg=bg)
        self.res_c = field_row(g, "Resolution", lambda q: ttk.Combobox(q, values=RESOLUTIONS, state="readonly"), 0, 1, bg=bg)
        self.model_lbl = lbl(c2, "", bg=bg, wraplength=420, justify="left")
        self.model_lbl.pack(anchor="w", padx=14, pady=6)
        Btn(c2, "Check / download models", self.models, "secondary").pack(anchor="w", padx=14, pady=(0, 12))

        c3 = self.section(b, "Attendance rules", row=1, column=0, sticky="nsew", padx=(0, 6), pady=6)
        ttk.Checkbutton(c3, text="Auto-mark attendance (no confirmation)", variable=self.flags["auto_mark"], style="Card.TCheckbutton",
                        command=lambda: self.flags["manual_confirm"].set(not self.flags["auto_mark"].get())).pack(anchor="w", padx=14, pady=2)
        ttk.Checkbutton(c3, text="Manual confirmation before marking", variable=self.flags["manual_confirm"], style="Card.TCheckbutton",
                        command=lambda: self.flags["auto_mark"].set(not self.flags["manual_confirm"].get())).pack(anchor="w", padx=14, pady=2)
        g = tk.Frame(c3, bg=bg)
        g.pack(fill="x", padx=8)
        g.grid_columnconfigure((0, 1), weight=1)
        field_row(g, "Late after (minutes past class start)", lambda q: ttk.Spinbox(q, from_=0, to=120, textvariable=self.v["late_grace"]), 0, 0, bg=bg)
        field_row(g, "Min. minutes before check-out", lambda q: ttk.Spinbox(q, from_=0, to=240, textvariable=self.v["checkout_min_minutes"]), 0, 1, bg=bg)
        field_row(g, "Attendance % threshold", lambda q: ttk.Spinbox(q, from_=1, to=100, textvariable=self.v["att_threshold"]), 1, 0, bg=bg)
        self.d_class = field_row(g, "Default class", lambda q: IdCombo(q), 2, 0, bg=bg)
        self.d_sess = field_row(g, "Default session", lambda q: IdCombo(q), 2, 1, bg=bg)
        self.d_loc = field_row(g, "Default location", lambda q: IdCombo(q), 3, 0, bg=bg)
        ttk.Checkbutton(c3, text="Count scheduled days with no attendance data as absent", variable=self.flags["count_nodata_absent"],
                        style="Card.TCheckbutton").pack(anchor="w", padx=14, pady=(6, 12))

        c4 = self.section(b, "Organization, reports and appearance", row=1, column=1, sticky="nsew", padx=(6, 0), pady=6)
        g = tk.Frame(c4, bg=bg)
        g.pack(fill="x", padx=8)
        g.grid_columnconfigure(0, weight=1)
        field_row(g, "Organization / institute name", lambda q: entry(q, self.v["org_name"]), 0, 0, bg=bg)
        field_row(g, "Report footer text", lambda q: entry(q, self.v["report_footer"]), 1, 0, bg=bg)
        field_row(g, "Default country code for phone numbers (e.g. +91)", lambda q: entry(q, self.v["default_cc"]), 2, 0, bg=bg)
        self.theme_c = field_row(g, "Theme", lambda q: ttk.Combobox(q, values=list(THEME_LABELS.values()), state="readonly"), 3, 0, bg=bg)
        ttk.Checkbutton(c4, text="Include signature lines in PDF reports", variable=self.flags["report_signature"], style="Card.TCheckbutton").pack(anchor="w", padx=14, pady=(4, 12))

        c5 = self.section(b, "Database", row=2, column=0, sticky="nsew", padx=(0, 6), pady=6)
        self.db_lbl = lbl(c5, "", bg=bg, wraplength=420, justify="left")
        self.db_lbl.pack(anchor="w", padx=14)
        r = tk.Frame(c5, bg=bg)
        r.pack(fill="x", padx=14, pady=(8, 12))
        Btn(r, "Backup database", self.backup, "secondary").pack(side="left", padx=(0, 6))
        Btn(r, "Restore backup", self.restore, "danger").pack(side="left")

        c6 = self.section(b, "Authorisation", row=2, column=1, sticky="nsew", padx=(6, 0), pady=6)
        self.pin_lbl = lbl(c6, "", bg=bg, wraplength=420, justify="left")
        self.pin_lbl.pack(anchor="w", padx=14)
        lbl(c6, "When a PIN is set it is required for deleting people, manual check-outs/records, restoring backups and "
                "parent notifications. It is stored only as a salted hash.", "small", bg=bg, wraplength=420, justify="left").pack(anchor="w", padx=14, pady=4)
        r = tk.Frame(c6, bg=bg)
        r.pack(fill="x", padx=14, pady=(4, 12))
        Btn(r, "Set / change PIN", self.set_pin, "secondary").pack(side="left", padx=(0, 6))
        Btn(r, "Remove PIN", self.clear_pin, "secondary").pack(side="left")

    def load(self):
        db = self.db
        for k, v in self.v.items():
            v.set(db.get(k))
        self.thr.set(safe_float(db.get("threshold"), 0.363))
        self.thr_lbl.configure(text=f"{self.thr.get():.3f}")
        self.flags["motion_check"].set(db.get("motion_check") == "1")
        self.flags["auto_mark"].set(db.get("attendance_mode") != "manual")
        self.flags["manual_confirm"].set(db.get("attendance_mode") == "manual")
        self.flags["report_signature"].set(db.get("report_signature") == "1")
        self.flags["count_nodata_absent"].set(db.get("count_nodata_absent") == "1")
        self.cam_c.set(db.get("camera_index"))
        self.res_c.set(db.get("camera_res"))
        self.d_class.set_items([(r["id"], r["name"]) for r in db.list_classes()], "(none)")
        self.d_sess.set_items([(r["id"], r["name"]) for r in db.list_named("sessions")], "(none)")
        self.d_loc.set_items([(r["id"], r["name"]) for r in db.list_named("locations")], "(none)")
        self.d_class.set_id(safe_int(db.get("default_class"), 0) or None)
        self.d_sess.set_id(safe_int(db.get("default_session"), 0) or None)
        self.d_loc.set_id(safe_int(db.get("default_location"), 0) or None)
        self.theme_c.set(THEME_LABELS.get(db.get("theme"), THEME_LABELS["dark"]))
        self.refresh_status()

    def refresh_status(self):
        eng = self.app.engine
        self.model_lbl.configure(text=("Models: ready (YuNet + SFace loaded)" if eng.ready else f"Models: {eng.error}"),
                                 fg=T["success"] if eng.ready else T["error"])
        ok, txt = self.db.status()
        self.db_lbl.configure(text=f"Database: {'OK' if ok else 'PROBLEM'} - {txt}\nPath: {self.db.path}",
                              fg=T["success"] if ok else T["error"])
        self.pin_lbl.configure(text="Admin PIN: " + ("set" if self.db.get("admin_pin") else "not set (anyone using this PC can do these actions)"))

    def save(self):
        num = {"min_face": (40, 300), "stable_frames": (1, 15), "cooldown_sec": (2, 300), "late_grace": (0, 120),
               "checkout_min_minutes": (0, 240), "att_threshold": (1, 100)}
        names = {"min_face": "Minimum face size", "stable_frames": "Frames to confirm", "cooldown_sec": "Cooldown",
                 "late_grace": "Late threshold", "checkout_min_minutes": "Minimum minutes before check-out",
                 "att_threshold": "Attendance % threshold"}
        for k, (lo, hi) in num.items():
            val = safe_int(self.v[k].get(), None)
            if val is None or not lo <= val <= hi:
                return self.app.warn(f"{names[k]} must be a whole number between {lo} and {hi}.")
        if not self.v["org_name"].get().strip():
            return self.app.warn("The organization name cannot be empty.")
        cc = self.v["default_cc"].get().strip()
        if cc and not re.fullmatch(r"\+\d{1,4}", cc):
            return self.app.warn("The country code must look like +91.")
        db = self.db
        for k in num:
            db.set(k, int(self.v[k].get()))
        for k in ("org_name", "report_footer"):
            db.set(k, self.v[k].get().strip())
        db.set("default_cc", cc)
        db.set("threshold", f"{self.thr.get():.3f}")
        db.set("motion_check", "1" if self.flags["motion_check"].get() else "0")
        db.set("attendance_mode", "auto" if self.flags["auto_mark"].get() else "manual")
        db.set("report_signature", "1" if self.flags["report_signature"].get() else "0")
        db.set("count_nodata_absent", "1" if self.flags["count_nodata_absent"].get() else "0")
        db.set("camera_index", self.cam_c.get() or "0")
        db.set("camera_res", self.res_c.get() or "640x480")
        db.set("default_class", self.d_class.get_id() or "")
        db.set("default_session", self.d_sess.get_id() or "")
        db.set("default_location", self.d_loc.get_id() or "")
        if "live" in self.app.pages:
            self.app.pages["live"].defaults_applied = False
        rev = {v: k for k, v in THEME_LABELS.items()}
        new_theme = rev.get(self.theme_c.get(), "dark")
        if new_theme != db.get("theme"):
            db.set("theme", new_theme)
            self.app.apply_theme()
        else:
            self.app.refresh_header()
        self.app.toast("Settings saved.", "success")

    def models(self):
        self.app.ensure_models(force_dialog=True)

    def backup(self):
        path = filedialog.asksaveasfilename(parent=self.app, defaultextension=".db", initialdir=str(EXPORT_DIR),
                                            initialfile=f"attendance_backup_{datetime.now():%Y%m%d_%H%M}.db",
                                            filetypes=[("SQLite database", "*.db")])
        if not path:
            return

        def done(_r, err):
            self.app.error(f"Backup failed: {err}") if err else self.app.info(f"Backup saved to:\n{path}")
        self.app.run_bg(lambda: self.db.backup_to(path), done)

    def restore(self):
        path = filedialog.askopenfilename(parent=self.app, filetypes=[("SQLite database", "*.db *.sqlite *.sqlite3"), ("All files", "*.*")])
        if not path:
            return
        ok, msg = Database.validate_backup(path)
        if not ok:
            return self.app.warn("This file cannot be restored.\n\n" + msg)
        if not self.app.ask(f"{msg}\n\nRestoring REPLACES all current data (people, attendance, settings).\nA safety copy of "
                            f"the current database is saved first.\n\nContinue?", danger=True):
            return
        if not self.app.require_pin("restore a backup"):
            return
        try:
            safety = self.db.restore_from(path)
        except Exception as e:  # noqa
            self.db.alert("Database error", "Restore failed", str(e))
            return self.app.error(f"Restore failed: {e}")
        self.app.engine.reload_gallery()
        set_theme(self.db.get("theme"))
        self.app.apply_theme()
        self.app.info(f"Backup restored.\nSafety copy of the previous data: {safety.name}")

    def set_pin(self):
        if self.db.get("admin_pin") and not self.app.require_pin("change the PIN"):
            return
        p1 = simpledialog.askstring("New PIN", "Enter a new PIN (at least 4 characters):", show="*", parent=self.app)
        if p1 is None:
            return
        if len(p1) < 4:
            return self.app.warn("The PIN must have at least 4 characters.")
        if simpledialog.askstring("Confirm PIN", "Enter the PIN again:", show="*", parent=self.app) != p1:
            return self.app.warn("The two PINs did not match.")
        self.db.set("admin_pin", hash_pin(p1))
        self.refresh_status()
        self.app.toast("PIN set.", "success")

    def clear_pin(self):
        if not self.db.get("admin_pin"):
            return self.app.info("No PIN is set.")
        if self.app.require_pin("remove the PIN"):
            self.db.set("admin_pin", "")
            self.refresh_status()
            self.app.toast("PIN removed.", "success")

    def on_show(self):
        self.load()


# ----------------------------------------------------------------------------
# 9. MAIN WINDOW
# ----------------------------------------------------------------------------
class App(tk.Tk):
    NAV = [("dashboard", "Dashboard", "\u2302", DashboardPage), ("live", "Live Attendance", "\u25C9", LivePage),
           ("enroll", "Enroll Person", "\u271A", EnrollPage), ("people", "People", "\u263B", PeoplePage),
           ("records", "Attendance Records", "\u2630", RecordsPage), ("analytics", "Analytics & Reports", "\u25A5", AnalyticsPage),
           ("classes", "Classes & Timetable", "\u25A6", ClassesPage), ("monthly", "Monthly Report", "\u25A4", MonthlyPage),
           ("sessions", "Sessions & Locations", "\u2691", SessionsPage), ("alerts", "Alerts", "\u26A0", AlertsPage),
           ("notifications", "Email & WhatsApp", "\u2709", NotificationsPage), ("settings", "Settings", "\u2699", SettingsPage)]

    def __init__(self):
        super().__init__()
        self.db = Database()
        set_theme(self.db.get("theme"))
        self.engine, self.att = FaceEngine(self.db), AttendanceService(self.db)
        self.rep, self.notif = ReportService(self.db), NotificationService(self.db)
        self.camera_status, self.pages, self.current = "Idle", {}, None
        self.uiq, self.toast_id, self.last_summary_try = queue.Queue(), None, 0.0
        self.title(APP_NAME)
        self.geometry("1366x820")
        self.minsize(1120, 680)
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self.report_callback_exception = self._tk_error
        apply_style(self)
        self.build_ui()
        self.engine.reload_gallery()
        self.after(80, self._pump)
        self.after(500, self.init_models)
        self.after(60000, self._scheduler)
        self.show_page("dashboard")
        self.check_dependencies()

    # -- startup -------------------------------------------------------------------------------------------
    def check_dependencies(self):
        missing = [n for n, m in (("opencv-python", cv2), ("Pillow", Image), ("matplotlib", Figure), ("openpyxl", openpyxl),
                                  ("reportlab", rl_colors)) if m is None]
        if missing:
            self.warn("Some packages are not installed, so those features are disabled:\n\n" + ", ".join(missing) +
                      "\n\nInstall them with:\npip install " + " ".join(missing))

    def init_models(self):
        if cv2 is None:
            return
        self.ensure_models()

    def ensure_models(self, force_dialog=False):
        """Download missing ONNX files (background) and load them."""
        def work():
            if ModelManager.missing():
                ok, msg = ModelManager.ensure(lambda m: self.uiq.put(lambda: self.toast(m, "info")))
                if not ok:
                    return False, msg
            return self.engine.load(), self.engine.error

        def done(res, err):
            ok, msg = (False, str(err)) if err else res
            if ok:
                self.toast("Face models loaded.", "success")
                if force_dialog:
                    self.info("Models are ready.")
            else:
                self.db.alert("Model error", "Face models unavailable", msg)
                self.toast("Face models unavailable - see Settings.", "error")
                if force_dialog:
                    self.warn(msg)
            if self.current == "settings":
                self.pages["settings"].refresh_status()
        if ModelManager.missing():
            self.toast("Downloading face models (first run only)...", "info")
        self.run_bg(work, done)

    def require_models(self):
        if self.engine.ready:
            return True
        if ModelManager.missing():
            if self.ask("The face detection / recognition models are missing.\n\nDownload them now (about 40 MB)?"):
                self.ensure_models()
            return False
        if not self.engine.load():
            self.warn(self.engine.error)
            return False
        return True

    # -- layout ---------------------------------------------------------------------------------------------
    def build_ui(self):
        for w in self.winfo_children():
            w.destroy()
        self.configure(bg=T["bg"])
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)
        side = tk.Frame(self, bg=T["sidebar"], width=232, highlightbackground=T["border"], highlightthickness=1)
        side.grid(row=0, column=0, sticky="ns")
        side.grid_propagate(False)
        side.pack_propagate(False)
        logo = tk.Frame(side, bg=T["sidebar"])
        logo.pack(fill="x", padx=18, pady=(20, 18))
        tk.Label(logo, text="\u25C9", font=(FONT, 20), bg=T["sidebar"], fg=T["accent"]).pack(side="left")
        lbl(logo, APP_NAME, "h2", bg=T["sidebar"]).pack(side="left", padx=8)
        self.nav = {}
        for key, text, icon, _cls in self.NAV:
            self.nav[key] = self.nav_item(side, key, text, icon)
        tk.Frame(side, bg=T["sidebar"]).pack(fill="both", expand=True)
        Btn(side, "Switch to " + ("light" if self.db.get("theme") == "dark" else "dark") + " theme", self.toggle_theme,
            "ghost").pack(fill="x", padx=14, pady=(0, 6))
        lbl(side, "Face recognition attendance", "small", bg=T["sidebar"]).pack(pady=(0, 12))

        main = tk.Frame(self, bg=T["bg"])
        main.grid(row=0, column=1, sticky="nsew")
        main.grid_columnconfigure(0, weight=1)
        main.grid_rowconfigure(1, weight=1)
        head = tk.Frame(main, bg=T["bg"])
        head.grid(row=0, column=0, sticky="ew", padx=20, pady=(14, 4))
        left = tk.Frame(head, bg=T["bg"])
        left.pack(side="left")
        self.h_title = lbl(left, "", "h1", bg=T["bg"])
        self.h_title.pack(anchor="w")
        self.h_date = lbl(left, "", "muted", bg=T["bg"])
        self.h_date.pack(anchor="w")
        prof = tk.Frame(head, bg=T["bg"], cursor="hand2")
        prof.pack(side="right")
        av = tk.Canvas(prof, width=40, height=40, bg=T["bg"], highlightthickness=0)
        av.create_oval(2, 2, 38, 38, fill=T["accent"], outline="")
        av.create_text(20, 20, text="A", fill=T["on_accent"], font=F["h2"])
        av.pack(side="right", padx=(10, 0))
        pt = tk.Frame(prof, bg=T["bg"])
        pt.pack(side="right")
        self.h_org = lbl(pt, "", "bold", bg=T["bg"])
        self.h_org.pack(anchor="e")
        lbl(pt, "Administrator", "small", bg=T["bg"]).pack(anchor="e")
        for w in (prof, av, pt, self.h_org):
            w.bind("<Button-1>", lambda e: self.show_page("settings"))
        self.content = tk.Frame(main, bg=T["bg"])
        self.content.grid(row=1, column=0, sticky="nsew")
        self.status = tk.Label(main, text="", anchor="w", bg=T["sidebar"], fg=T["muted"], font=F["small"], padx=14, pady=4)
        self.status.grid(row=2, column=0, sticky="ew")
        self.refresh_header()
        self._clock()

    def nav_item(self, parent, key, text, icon):
        f = tk.Frame(parent, bg=T["sidebar"], cursor="hand2")
        f.pack(fill="x", padx=10, pady=1)
        bar = tk.Frame(f, bg=T["sidebar"], width=3)
        bar.pack(side="left", fill="y")
        ic = tk.Label(f, text=icon, bg=T["sidebar"], fg=T["muted"], font=(FONT, 12), width=3)
        ic.pack(side="left", pady=8)
        tx = tk.Label(f, text=text, bg=T["sidebar"], fg=T["muted"], font=F["base"], anchor="w")
        tx.pack(side="left", fill="x", expand=True)
        parts = (f, ic, tx)

        def paint(bg, fg):
            for w in parts:
                w.configure(bg=bg)
            ic.configure(fg=fg)
            tx.configure(fg=fg)
        item = dict(frame=f, bar=bar, paint=paint)
        for w in parts:
            w.bind("<Button-1>", lambda e, k=key: self.show_page(k))
            w.bind("<Enter>", lambda e, k=key: self.current != k and paint(T["hover"], T["text"]))
            w.bind("<Leave>", lambda e, k=key: self.current != k and paint(T["sidebar"], T["muted"]))
        return item

    def _clock(self):
        try:
            self.h_date.configure(text=datetime.now().strftime("%A, %d %B %Y   %H:%M"))
            self.after(20000, self._clock)
        except tk.TclError:
            pass

    def refresh_header(self):
        self.h_org.configure(text=self.db.get("org_name"))
        if self.current:
            self.h_title.configure(text=self.pages[self.current].title)

    def show_page(self, key, **kw):
        if self.current and self.current in self.pages:
            try:
                self.pages[self.current].on_hide()
            except Exception:  # noqa
                log_exc("on_hide")
            self.pages[self.current].pack_forget()
        if key not in self.pages:
            cls = next(c for k, _, _, c in self.NAV if k == key)
            self.pages[key] = cls(self, self.content)
        self.current = key
        for k, item in self.nav.items():
            if k == key:
                item["paint"](T["select"], T["accent"])
                item["bar"].configure(bg=T["accent"])
            else:
                item["paint"](T["sidebar"], T["muted"])
                item["bar"].configure(bg=T["sidebar"])
        page = self.pages[key]
        page.pack(fill="both", expand=True)
        self.h_title.configure(text=page.title)
        try:
            page.on_show()
            if kw and hasattr(page, "goto"):
                page.goto(**kw)
        except Exception as e:  # noqa
            log_exc("on_show " + key)
            self.db.alert("Database error", f"Page '{key}' failed to load", str(e))
            self.toast(f"Could not fully load this page: {e}", "error")

    def start_from_timetable(self, tid):
        row = self.db.timetable_entry(tid)
        if not row:
            return self.warn("That timetable entry no longer exists.")
        if row["day_of_week"] != datetime.now().weekday():
            if not self.ask(f"This entry is scheduled for {DAYS[row['day_of_week']]}, but today is "
                            f"{DAYS[datetime.now().weekday()]}.\n\nStart attendance anyway?"):
                return
        self.show_page("live")
        live = self.pages["live"]
        live.apply_slot(row)
        live.start()

    # -- theme --------------------------------------------------------------------------------------------------
    def toggle_theme(self):
        self.db.set("theme", "light" if self.db.get("theme") == "dark" else "dark")
        self.apply_theme()

    def apply_theme(self):
        """Rebuild every page in the new colours (cameras are released first)."""
        cur = self.current or "dashboard"
        for p in self.pages.values():
            try:
                p.on_hide()
            except Exception:  # noqa
                pass
        for p in self.pages.values():
            p.destroy()
        self.pages, self.current = {}, None
        set_theme(self.db.get("theme"))
        apply_style(self)
        self.build_ui()
        self.show_page(cur)

    # -- messaging ------------------------------------------------------------------------------------------------
    def toast(self, msg, kind="info"):
        col = {"success": T["success"], "error": T["error"], "warning": T["warning"]}.get(kind, T["muted"])
        try:
            self.status.configure(text=msg, fg=col)
            if self.toast_id:
                self.after_cancel(self.toast_id)
            self.toast_id = self.after(7000, lambda: self.status.configure(text=""))
        except tk.TclError:
            pass

    def info(self, msg):
        self.toast(msg.split("\n")[0], "success")
        messagebox.showinfo(APP_NAME, msg, parent=self)

    def warn(self, msg):
        self.toast(msg.split("\n")[0], "warning")
        messagebox.showwarning(APP_NAME, msg, parent=self)

    def error(self, msg):
        self.toast(msg.split("\n")[0], "error")
        messagebox.showerror(APP_NAME, msg, parent=self)

    def ask(self, msg, danger=False):
        return messagebox.askyesno(APP_NAME, msg, icon="warning" if danger else "question", parent=self)

    def require_pin(self, action):
        stored = self.db.get("admin_pin")
        if not stored:
            return True
        pin = simpledialog.askstring("Authorisation required", f"Enter the admin PIN to {action}:", show="*", parent=self)
        if pin is not None and check_pin(pin, stored):
            return True
        if pin is not None:
            self.warn("Incorrect PIN.")
        return False

    def _tk_error(self, exc, val, tb):
        traceback.print_exception(exc, val, tb)
        if isinstance(val, sqlite3.Error):
            try:
                self.db.alert("Database error", "Unexpected database error", str(val))
            except Exception:  # noqa
                pass
        self.toast(f"Unexpected error: {val}", "error")

    # -- background work -------------------------------------------------------------------------------------------
    def run_bg(self, work, done=None):
        """Run work() in a thread. done(result, error) is executed back on the Tk thread."""
        def target():
            try:
                res, err = work(), None
            except Exception as e:  # noqa
                res, err = None, e
                log_exc("background")
            if done:
                self.uiq.put(lambda: done(res, err))
        threading.Thread(target=target, daemon=True).start()

    def _pump(self):
        try:
            while True:
                self.uiq.get_nowait()()
        except queue.Empty:
            pass
        except Exception:  # noqa
            log_exc("ui queue")
        try:
            self.after(80, self._pump)
        except tk.TclError:
            pass

    def _scheduler(self):
        """Once a minute: send the daily absentee summary ONLY if the user enabled automatic sending."""
        try:
            ns = self.db.get_ns
            if ns("summary_enabled") == "1" and ns("summary_auto") == "1" and time.time() - self.last_summary_try > 900:
                now = datetime.now()
                if now.strftime("%H:%M") >= (ns("summary_time") or "17:00"):
                    scope_s, ch, to = ns("summary_scope"), ns("summary_channel"), ns("summary_recipient")
                    scope = "All"
                    if scope_s and scope_s != "All" and ":" in scope_s:
                        k, v = scope_s.split(":", 1)
                        scope = (k, int(v) if k == "class" else v)
                    key = f"summary:{now.date()}:{scope if scope == 'All' else scope[0] + str(scope[1])}:{ch}:{to}"
                    if to and not self.notif.already_sent(key):
                        self.last_summary_try = time.time()
                        txt = self.rep.format_absentee(now.date(), self.rep.absentee_summary(now.date(), scope))
                        self.run_bg(lambda: self.notif.deliver(ch, to, f"Attendance summary {now.date()}", txt, key),
                                    lambda r, e: self.toast("Automatic summary: " + (str(e) if e else r[1]),
                                                            "success" if (r and r[0]) else "error"))
        except Exception:  # noqa
            log_exc("scheduler")
        self.after(60000, self._scheduler)

    def on_close(self):
        for p in self.pages.values():
            try:
                p.on_hide()           # stops cameras and cancels page timers
            except Exception:  # noqa
                pass
        self.db.close()
        self.destroy()


def main():
    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()
