"""
House Activity Tracker — six rooms, toilet cleaning, electricity payments.

Mobile-friendly web app for iPhone Safari. Data stored in SQLite.
"""
from __future__ import annotations

import os
import sqlite3
from contextlib import contextmanager
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Iterator

from flask import Flask, g, jsonify, render_template, request

APP_DIR = Path(__file__).resolve().parent
DB_PATH = Path(os.getenv("HOUSE_DB_PATH", APP_DIR / "data" / "house.db"))
WEB_HOST = os.getenv("WEB_HOST", "0.0.0.0")
WEB_PORT = int(os.getenv("WEB_PORT", "5050"))
ACCESS_TOKEN = (os.getenv("HOUSE_ACCESS_TOKEN") or "").strip()

TOILET_INTERVAL_DAYS = int(os.getenv("TOILET_INTERVAL_DAYS", "3"))
ELECTRICITY_INTERVAL_DAYS = int(os.getenv("ELECTRICITY_INTERVAL_DAYS", "30"))
ROOM_STALE_DAYS = int(os.getenv("ROOM_STALE_DAYS", "7"))

DEFAULT_ROOMS = [
    ("Living Room", "🛋️"),
    ("Kitchen", "🍳"),
    ("Bedroom 1", "🛏️"),
    ("Bedroom 2", "🛏️"),
    ("Bedroom 3", "🛏️"),
    ("Store / Hall", "📦"),
]

ROOM_ACTIVITY_TYPES = [
    ("clean", "General clean"),
    ("sweep_mop", "Sweep & mop"),
    ("organize", "Organize"),
    ("deep_clean", "Deep clean"),
    ("laundry", "Laundry"),
    ("other", "Other"),
]

flask_app = Flask(__name__, template_folder="templates", static_folder="static")


def _today() -> date:
    return date.today()


def _parse_date(value: str | None, default: date | None = None) -> date:
    if not value:
        return default or _today()
    return date.fromisoformat(value)


@contextmanager
def db_conn() -> Iterator[sqlite3.Connection]:
    DB_PATH.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    try:
        yield conn
        conn.commit()
    finally:
        conn.close()


def init_db() -> None:
    with db_conn() as conn:
        conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS rooms (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL UNIQUE,
                icon TEXT NOT NULL DEFAULT '🏠',
                sort_order INTEGER NOT NULL DEFAULT 0,
                created_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS room_activities (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                room_id INTEGER NOT NULL REFERENCES rooms(id) ON DELETE CASCADE,
                activity_type TEXT NOT NULL,
                done_by TEXT NOT NULL DEFAULT '',
                notes TEXT NOT NULL DEFAULT '',
                done_at TEXT NOT NULL,
                created_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS toilet_cleanings (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                cleaned_by TEXT NOT NULL DEFAULT '',
                notes TEXT NOT NULL DEFAULT '',
                cleaned_at TEXT NOT NULL,
                created_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS electricity_payments (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                amount REAL NOT NULL,
                units_kwh REAL,
                paid_by TEXT NOT NULL DEFAULT '',
                paid_at TEXT NOT NULL,
                due_date TEXT,
                notes TEXT NOT NULL DEFAULT '',
                created_at TEXT NOT NULL
            );
            """
        )
        count = conn.execute("SELECT COUNT(*) FROM rooms").fetchone()[0]
        if count == 0:
            now = datetime.now().isoformat(timespec="seconds")
            for idx, (name, icon) in enumerate(DEFAULT_ROOMS):
                conn.execute(
                    "INSERT INTO rooms (name, icon, sort_order, created_at) VALUES (?, ?, ?, ?)",
                    (name, icon, idx, now),
                )


def _authorized() -> bool:
    if not ACCESS_TOKEN:
        return True
    token = (request.args.get("token") or request.headers.get("X-Access-Token") or "").strip()
    auth = request.headers.get("Authorization", "")
    if auth.lower().startswith("bearer "):
        token = auth[7:].strip()
    return token == ACCESS_TOKEN


def _auth_json():
    return jsonify({"ok": False, "error": "Unauthorized"}), 401


def _days_since(iso_date: str | None) -> int | None:
    if not iso_date:
        return None
    d = date.fromisoformat(iso_date[:10])
    return (_today() - d).days


def _status_from_days(days: int | None, warn: int, critical: int) -> str:
    if days is None:
        return "unknown"
    if days >= critical:
        return "overdue"
    if days >= warn:
        return "due"
    return "ok"


def _room_summary(conn: sqlite3.Connection, room: sqlite3.Row) -> dict[str, Any]:
    last = conn.execute(
        """
        SELECT * FROM room_activities
        WHERE room_id = ?
        ORDER BY done_at DESC, id DESC
        LIMIT 1
        """,
        (room["id"],),
    ).fetchone()
    days = _days_since(last["done_at"]) if last else None
    activity_label = ""
    if last:
        for code, label in ROOM_ACTIVITY_TYPES:
            if code == last["activity_type"]:
                activity_label = label
                break
        if not activity_label:
            activity_label = last["activity_type"]
    return {
        "id": room["id"],
        "name": room["name"],
        "icon": room["icon"],
        "last_activity": {
            "type": last["activity_type"] if last else None,
            "type_label": activity_label or None,
            "done_by": last["done_by"] if last else None,
            "done_at": last["done_at"][:10] if last else None,
            "notes": last["notes"] if last else None,
        }
        if last
        else None,
        "days_since": days,
        "status": _status_from_days(days, ROOM_STALE_DAYS - 2, ROOM_STALE_DAYS),
    }


def _toilet_summary(conn: sqlite3.Connection) -> dict[str, Any]:
    last = conn.execute(
        "SELECT * FROM toilet_cleanings ORDER BY cleaned_at DESC, id DESC LIMIT 1"
    ).fetchone()
    days = _days_since(last["cleaned_at"]) if last else None
    next_due = None
    if last:
        next_due = (date.fromisoformat(last["cleaned_at"][:10]) + timedelta(days=TOILET_INTERVAL_DAYS)).isoformat()
    return {
        "last_cleaning": {
            "cleaned_by": last["cleaned_by"] if last else None,
            "cleaned_at": last["cleaned_at"][:10] if last else None,
            "notes": last["notes"] if last else None,
        }
        if last
        else None,
        "days_since": days,
        "interval_days": TOILET_INTERVAL_DAYS,
        "next_due": next_due,
        "status": _status_from_days(days, TOILET_INTERVAL_DAYS - 1, TOILET_INTERVAL_DAYS),
    }


def _electricity_summary(conn: sqlite3.Connection) -> dict[str, Any]:
    last = conn.execute(
        "SELECT * FROM electricity_payments ORDER BY paid_at DESC, id DESC LIMIT 1"
    ).fetchone()
    days = _days_since(last["paid_at"]) if last else None
    next_due = None
    if last:
        if last["due_date"]:
            next_due = last["due_date"][:10]
        else:
            next_due = (
                date.fromisoformat(last["paid_at"][:10]) + timedelta(days=ELECTRICITY_INTERVAL_DAYS)
            ).isoformat()
    days_until_due = None
    if next_due:
        days_until_due = (date.fromisoformat(next_due) - _today()).days
    status = "ok"
    if days_until_due is not None:
        if days_until_due < 0:
            status = "overdue"
        elif days_until_due <= 5:
            status = "due"
    elif days is not None and days >= ELECTRICITY_INTERVAL_DAYS:
        status = "overdue"
    return {
        "last_payment": {
            "amount": last["amount"] if last else None,
            "units_kwh": last["units_kwh"] if last else None,
            "paid_by": last["paid_by"] if last else None,
            "paid_at": last["paid_at"][:10] if last else None,
            "due_date": last["due_date"][:10] if last and last["due_date"] else None,
            "notes": last["notes"] if last else None,
        }
        if last
        else None,
        "days_since": days,
        "interval_days": ELECTRICITY_INTERVAL_DAYS,
        "next_due": next_due,
        "days_until_due": days_until_due,
        "status": status,
    }


@flask_app.before_request
def _check_auth():
    if request.path.startswith("/static/"):
        return None
    if request.path == "/health":
        return None
    if not _authorized():
        if request.path.startswith("/api/"):
            return _auth_json()
        return render_template("login.html"), 401
    return None


@flask_app.get("/health")
def health():
    return jsonify({"ok": True, "db": str(DB_PATH)})


@flask_app.get("/")
def index():
    return render_template("index.html", activity_types=ROOM_ACTIVITY_TYPES)


@flask_app.get("/api/dashboard")
def api_dashboard():
    with db_conn() as conn:
        rooms = conn.execute("SELECT * FROM rooms ORDER BY sort_order, id").fetchall()
        return jsonify(
            {
                "ok": True,
                "today": _today().isoformat(),
                "rooms": [_room_summary(conn, r) for r in rooms],
                "toilet": _toilet_summary(conn),
                "electricity": _electricity_summary(conn),
                "activity_types": [{"code": c, "label": l} for c, l in ROOM_ACTIVITY_TYPES],
            }
        )


@flask_app.get("/api/rooms/<int:room_id>/history")
def room_history(room_id: int):
    with db_conn() as conn:
        rows = conn.execute(
            """
            SELECT * FROM room_activities
            WHERE room_id = ?
            ORDER BY done_at DESC, id DESC
            LIMIT 30
            """,
            (room_id,),
        ).fetchall()
        return jsonify({"ok": True, "history": [dict(r) for r in rows]})


@flask_app.post("/api/rooms/<int:room_id>/activities")
def log_room_activity(room_id: int):
    data = request.get_json(silent=True) or {}
    activity_type = (data.get("activity_type") or "clean").strip()
    done_by = (data.get("done_by") or "").strip()
    notes = (data.get("notes") or "").strip()
    done_at = _parse_date(data.get("done_at")).isoformat()
    now = datetime.now().isoformat(timespec="seconds")
    with db_conn() as conn:
        room = conn.execute("SELECT id FROM rooms WHERE id = ?", (room_id,)).fetchone()
        if not room:
            return jsonify({"ok": False, "error": "Room not found"}), 404
        conn.execute(
            """
            INSERT INTO room_activities (room_id, activity_type, done_by, notes, done_at, created_at)
            VALUES (?, ?, ?, ?, ?, ?)
            """,
            (room_id, activity_type, done_by, notes, done_at, now),
        )
    return jsonify({"ok": True})


@flask_app.get("/api/toilet/history")
def toilet_history():
    with db_conn() as conn:
        rows = conn.execute(
            "SELECT * FROM toilet_cleanings ORDER BY cleaned_at DESC, id DESC LIMIT 30"
        ).fetchall()
        return jsonify({"ok": True, "history": [dict(r) for r in rows]})


@flask_app.post("/api/toilet/cleanings")
def log_toilet_cleaning():
    data = request.get_json(silent=True) or {}
    cleaned_by = (data.get("cleaned_by") or "").strip()
    notes = (data.get("notes") or "").strip()
    cleaned_at = _parse_date(data.get("cleaned_at")).isoformat()
    now = datetime.now().isoformat(timespec="seconds")
    with db_conn() as conn:
        conn.execute(
            """
            INSERT INTO toilet_cleanings (cleaned_by, notes, cleaned_at, created_at)
            VALUES (?, ?, ?, ?)
            """,
            (cleaned_by, notes, cleaned_at, now),
        )
    return jsonify({"ok": True})


@flask_app.get("/api/electricity/history")
def electricity_history():
    with db_conn() as conn:
        rows = conn.execute(
            "SELECT * FROM electricity_payments ORDER BY paid_at DESC, id DESC LIMIT 30"
        ).fetchall()
        return jsonify({"ok": True, "history": [dict(r) for r in rows]})


@flask_app.post("/api/electricity/payments")
def log_electricity_payment():
    data = request.get_json(silent=True) or {}
    amount = float(data.get("amount") or 0)
    if amount <= 0:
        return jsonify({"ok": False, "error": "Amount is required"}), 400
    units = data.get("units_kwh")
    units_kwh = float(units) if units not in (None, "") else None
    paid_by = (data.get("paid_by") or "").strip()
    notes = (data.get("notes") or "").strip()
    paid_at = _parse_date(data.get("paid_at")).isoformat()
    due_date = data.get("due_date")
    due_iso = _parse_date(due_date).isoformat() if due_date else None
    now = datetime.now().isoformat(timespec="seconds")
    with db_conn() as conn:
        conn.execute(
            """
            INSERT INTO electricity_payments
            (amount, units_kwh, paid_by, paid_at, due_date, notes, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            (amount, units_kwh, paid_by, paid_at, due_iso, notes, now),
        )
    return jsonify({"ok": True})


def main() -> None:
    init_db()
    print(f"House tracker on http://{WEB_HOST}:{WEB_PORT}/")
    if ACCESS_TOKEN:
        print("Access token required.")
    else:
        print("WARNING: HOUSE_ACCESS_TOKEN not set.")
    from waitress import serve

    serve(flask_app, host=WEB_HOST, port=WEB_PORT, threads=4)


if __name__ == "__main__":
    main()
