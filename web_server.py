"""
IUB web dashboard — view the hourly health report from a phone or browser.

Run on the TIGO server (same folder as app.py):
  python web_server.py

Or use run_web.ps1 on Windows.
"""
from __future__ import annotations

import datetime as dt
import io
import os
import threading
import time
from typing import Any

import pyodbc
from flask import Flask, Response, jsonify, request, send_file

import app as iub

WEB_HOST = os.getenv("WEB_HOST", "0.0.0.0")
WEB_PORT = int(os.getenv("WEB_PORT", "8080"))
WEB_ACCESS_TOKEN = (os.getenv("WEB_ACCESS_TOKEN") or "").strip()
CACHE_TTL_SECONDS = int(os.getenv("WEB_CACHE_TTL_SECONDS", "300"))

_cache_lock = threading.Lock()
_cache_snapshot: iub.ReportSnapshot | None = None
_cache_loaded_at: float | None = None
_cache_error: str | None = None

flask_app = Flask(__name__)


def _authorized() -> bool:
    if not WEB_ACCESS_TOKEN:
        return True
    token = (request.args.get("token") or "").strip()
    if token and token == WEB_ACCESS_TOKEN:
        return True
    auth = request.headers.get("Authorization", "")
    if auth.lower().startswith("bearer "):
        return auth[7:].strip() == WEB_ACCESS_TOKEN
    return False


def _auth_required_response() -> tuple[Response, int]:
    return (
        Response(
            "Unauthorized. Add ?token=YOUR_TOKEN or Authorization: Bearer YOUR_TOKEN",
            status=401,
            mimetype="text/plain",
        ),
        401,
    )


def _load_snapshot(*, force: bool = False) -> iub.ReportSnapshot:
    global _cache_snapshot, _cache_loaded_at, _cache_error

    now = time.monotonic()
    with _cache_lock:
        if (
            not force
            and _cache_snapshot is not None
            and _cache_loaded_at is not None
            and (now - _cache_loaded_at) < CACHE_TTL_SECONDS
        ):
            return _cache_snapshot

    try:
        with pyodbc.connect(iub.DEFAULT_SQL_CONN) as conn:
            snapshot = iub.build_report_snapshot(conn.cursor())
    except Exception as exc:
        with _cache_lock:
            _cache_error = str(exc)
        raise

    with _cache_lock:
        _cache_snapshot = snapshot
        _cache_loaded_at = now
        _cache_error = None
    return snapshot


def _snapshot_to_json(snapshot: iub.ReportSnapshot) -> dict[str, Any]:
    minor_n, major_n, critical_n = snapshot.band_counts
    return {
        "generated_at": snapshot.generated_at.isoformat(timespec="seconds"),
        "latest_hour": snapshot.latest_hour.isoformat(timespec="seconds"),
        "baseline_hour": snapshot.week_ago_hour.isoformat(timespec="seconds"),
        "status": snapshot.status_label,
        "status_description": snapshot.status_desc,
        "comparison_note": snapshot.comparison_note,
        "recent_hours": [h.isoformat(timespec="seconds") for h in snapshot.recent_hours],
        "bands": {
            "minor": minor_n,
            "major": major_n,
            "critical": critical_n,
            "total": minor_n + major_n + critical_n,
        },
        "sites": {
            "reported": len(snapshot.report_alerts),
            "listed_major_critical": len(snapshot.display_alerts),
            "regions": len(snapshot.display_groups),
        },
        "build": iub.IUB_BUILD,
    }


def _wrap_dashboard_html(snapshot: iub.ReportSnapshot) -> str:
    refresh_meta = (
        f'<meta http-equiv="refresh" content="{max(CACHE_TTL_SECONDS, 60)}">'
        if CACHE_TTL_SECONDS > 0
        else ""
    )
    banner = f"""
    <div style="background:#1a237e;color:#fff;padding:10px 14px;font-family:Segoe UI,Arial,sans-serif;
                font-size:12px;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:8px;">
      <span>IUB Live Dashboard · {snapshot.status_label}</span>
      <span>Updated {snapshot.generated_at:%Y-%m-%d %H:%M} · auto-refresh {CACHE_TTL_SECONDS}s</span>
    </div>
    """
    html = snapshot.html_body
    if "<body" in html:
        return html.replace("<body", f"{refresh_meta}\n{banner}\n<body", 1)
    return refresh_meta + banner + html


@flask_app.get("/health")
def health() -> Response:
    with _cache_lock:
        stale = _cache_error
        has_cache = _cache_snapshot is not None
    if stale and not has_cache:
        return jsonify({"ok": False, "error": stale}), 503
    return jsonify({"ok": True, "build": iub.IUB_BUILD, "cached": has_cache})


@flask_app.get("/api/status")
def api_status() -> Response:
    if not _authorized():
        return _auth_required_response()
    try:
        snapshot = _load_snapshot()
    except Exception as exc:
        return jsonify({"ok": False, "error": str(exc)}), 503
    payload = _snapshot_to_json(snapshot)
    payload["ok"] = True
    return jsonify(payload)


@flask_app.post("/api/refresh")
def api_refresh() -> Response:
    if not _authorized():
        return _auth_required_response()
    try:
        snapshot = _load_snapshot(force=True)
    except Exception as exc:
        return jsonify({"ok": False, "error": str(exc)}), 503
    payload = _snapshot_to_json(snapshot)
    payload["ok"] = True
    payload["refreshed"] = True
    return jsonify(payload)


@flask_app.get("/api/download")
def api_download() -> Response:
    if not _authorized():
        return _auth_required_response()
    try:
        snapshot = _load_snapshot()
    except Exception as exc:
        return jsonify({"ok": False, "error": str(exc)}), 503
    return send_file(
        io.BytesIO(snapshot.report_bytes),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name=snapshot.report_filename,
    )


@flask_app.get("/")
def dashboard() -> Response:
    if not _authorized():
        return _auth_required_response()
    try:
        snapshot = _load_snapshot()
    except Exception as exc:
        body = f"""
        <!DOCTYPE html>
        <html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
        <title>IUB Dashboard</title></head>
        <body style="font-family:Segoe UI,Arial,sans-serif;padding:24px;">
          <h1>IUB Dashboard unavailable</h1>
          <p>{exc}</p>
          <p><a href="/api/refresh?token={WEB_ACCESS_TOKEN}">Retry</a></p>
        </body></html>
        """
        return Response(body, status=503, mimetype="text/html")
    return Response(_wrap_dashboard_html(snapshot), mimetype="text/html")


def main() -> None:
    print(
        f"IUB web dashboard on http://{WEB_HOST}:{WEB_PORT}/ "
        f"(build {iub.IUB_BUILD}, cache {CACHE_TTL_SECONDS}s)"
    )
    if WEB_ACCESS_TOKEN:
        print("Access token required (?token=... or Bearer header).")
    else:
        print("WARNING: WEB_ACCESS_TOKEN not set — dashboard is open on the network.")

    from waitress import serve

    serve(flask_app, host=WEB_HOST, port=WEB_PORT, threads=4)


if __name__ == "__main__":
    main()
