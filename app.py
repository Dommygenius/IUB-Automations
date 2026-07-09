"""
IUB hourly health report — Iub_rejection_DL and Frames_Too_Late vs same hour last week.

Source: [GSM_KPI].[dbo].[IUB_HRLY]
Report lag: DATA_LAG_HOURS (default 2) — IUB_HRLY is ~2h behind wall clock
(e.g. at 10:00 now the latest loaded hour is 08:00).
"""
from __future__ import annotations

import datetime as dt
import html
import io
import os
import smtplib
import sys
import uuid
from email.message import EmailMessage
from dataclasses import dataclass
from typing import Dict, List, Sequence, Tuple

import pyodbc
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter

def _env_bool(name: str, default: bool) -> bool:
    raw = os.getenv(name)
    if raw is None:
        return default
    return raw.strip().lower() in ("1", "true", "yes", "on")


# ========================
# SMTP CONFIG (override via environment variables)
# ========================
SMTP_HOST = os.getenv("SMTP_HOST", "mail-eu.smtp2go.com")
SMTP_PORT = int(os.getenv("SMTP_PORT", "2525"))
SMTP_USER = os.getenv("SMTP_USER", "huawei.automation@tigo.co.tz")
SMTP_PASS = os.getenv("SMTP_PASS", "3LG8Knzb7e65pr6!d5H@8XLMCF?ajT")
FROM_EMAIL = os.getenv("FROM_EMAIL", SMTP_USER)
FROM_NAME = os.getenv("FROM_NAME", "YAS HUAWEI-MS")

TO_EMAILS = [
    "dominick.mbise@huawei.co.tz",
    "edwin.kinyaiya@huawei.co.tz",
    "stigoslaus.renard@huawei.com",
    "l.nkya@newl.co.tz",
    "pascal.alango1@huawei.co.tz",
    "Gerald.David.Mukasa3@huawei-partners.co.tz",
    "adam.iddy.urassa1@huawei.com",
    "emmanuel.madoshi.manoni2@huawei.co.tz",
    "zuwena.hamoud.salum97@huawei.co.tz",
    "mussa.mpangala.salum1@huawei-partners.co.tz",
    "juma.bakari.mtimali3@huawei.co.tz",
]
CC_EMAILS: List[str] = []

# When True, send only to TEST_GROUP_NAMES (+ optional TEST_TO_EMAILS), not production lists.
TEST_MAIL = _env_bool("TEST_MAIL", False)
TEST_GROUP_NAMES = [
    "NPM GURU",
]
TEST_TO_EMAILS: List[str] = []

USE_DB_RECIPIENTS = _env_bool("USE_DB_RECIPIENTS", True)
GROUP_NAMES = [
    "TX",
    "IP",
    "PE_TX",
    "FME",
]

# ========================
# DB
# ========================
DEFAULT_SQL_CONN = os.getenv(
    "SQL_CONN",
    (
        "DRIVER={ODBC Driver 17 for SQL Server};"
        "SERVER=TIGO;"
        "DATABASE=GSM_KPI;"
        "UID=pmuser;"
        "PWD=Pmuser@123;"
    ),
)

RECIPIENT_TABLE = "[CONFIG_DATA].[dbo].[users]"
RECIPIENT_EMAIL_COLUMN = "email"
RECIPIENT_GROUP_COLUMN = "[group]"
RECIPIENT_ACTIVE_FLAG_COLUMN = "flag"

IUB_TABLE = "[GSM_KPI].[dbo].[IUB_HRLY]"
METRIC_COLUMNS = ("Iub_rejection_DL", "Frames_Too_Late")
DL_METRIC = "Iub_rejection_DL"

# IUB warehouse is ~2h behind clock; report uses newest hour actually loaded in DB.
DATA_LAG_HOURS = 2
# Last N loaded hours shown in HTML for TX (e.g. 07:00, 08:00, 09:00).
RECENT_HOURS_WINDOW = 3
LOOKBACK_HOURS = 24 * 14
LOOKBACK_DAYS = 21  # DATE_ID filter — must cover D-7 plus lag
# When IUB_HRLY has < 7 days of history, compare D to previous hour same day instead of D-7.
# Change in this file, or in PowerShell before run:
#   $env:ALLOW_INTRADAY_WHEN_NO_WEEKLY = "false"
# (False requires 7+ days of DATE_ID history or the job will fail.)
ALLOW_INTRADAY_WHEN_NO_WEEKLY = _env_bool("ALLOW_INTRADAY_WHEN_NO_WEEKLY", True)
MIN_DAYS_FOR_WEEKLY_BASELINE = 7
EMAIL_PREVIEW_ROWS = 40
SEND_HEALTHY_STATUS_EMAIL = True

# Last-hour Δ % must be >= this to appear in mail/dashboard (sorted largest first).
REPORT_MIN_DELTA_PCT = 2.0
# Also require at least this many counts increase on D vs baseline (stops 2979 noise on 1h compare).
MIN_ABSOLUTE_INCREASE = 2.0
# Delta % vs baseline: (last_hr - baseline) / last_hr * 100
CRITICAL_DELTA = 2.0  # % — report/attachment inclusion threshold
MAJOR_DELTA = 2.0  # %
# Severity bands (last hour): Normal 0–2 (hidden), Minor 2–4, Major 4–8, Critical ≥8
BAND_CRITICAL_PCT = 8.0
BAND_MAJOR_PCT = 4.0
BAND_MINOR_PCT = 2.0
# HTML regional tables and Excel listing: Major (4–8 %) and Critical (≥ 8 %) only
DISPLAY_LIST_MIN_PCT = BAND_MAJOR_PCT
# Max rows in HTML leaderboard (email size); Excel still has full list.
DASHBOARD_MAX_ROWS = 40

SMTP_DEBUG = False

# Production deploy tag (GO_PRODUCTION.ps1 checks this)
IUB_BUILD = "20260709-iub-web"


def normalize_email_list(items: Sequence[str]) -> List[str]:
    seen: set[str] = set()
    result: List[str] = []
    for item in items:
        email = (item or "").strip()
        if not email:
            continue
        lower = email.lower()
        if lower in seen:
            continue
        seen.add(lower)
        result.append(email)
    return result


def fetch_db_recipients(
    cursor: pyodbc.Cursor,
    group_names: Sequence[str] | None = None,
) -> List[str]:
    if not USE_DB_RECIPIENTS:
        return []

    groups = list(group_names if group_names is not None else GROUP_NAMES)
    if groups:
        placeholders = ",".join("?" for _ in groups)
        sql = f"""
            SELECT DISTINCT {RECIPIENT_EMAIL_COLUMN} AS email
            FROM {RECIPIENT_TABLE}
            WHERE {RECIPIENT_ACTIVE_FLAG_COLUMN} = 1
              AND {RECIPIENT_GROUP_COLUMN} IN ({placeholders})
              AND {RECIPIENT_EMAIL_COLUMN} IS NOT NULL
              AND LTRIM(RTRIM({RECIPIENT_EMAIL_COLUMN})) <> ''
        """
        rows = cursor.execute(sql, groups).fetchall()
    else:
        sql = f"""
            SELECT DISTINCT {RECIPIENT_EMAIL_COLUMN} AS email
            FROM {RECIPIENT_TABLE}
            WHERE {RECIPIENT_ACTIVE_FLAG_COLUMN} = 1
              AND {RECIPIENT_EMAIL_COLUMN} IS NOT NULL
              AND LTRIM(RTRIM({RECIPIENT_EMAIL_COLUMN})) <> ''
        """
        rows = cursor.execute(sql).fetchall()

    return [r.email for r in rows if getattr(r, "email", None)]


def format_kpi_display(kpi_name: str) -> str:
    labels = {
        "Iub_rejection_DL": "DL",
        "Frames_Too_Late": "FTL",
    }
    return labels.get(kpi_name, kpi_name.replace("_", " "))


def object_key(rnc: str, reg: str, rbs: str) -> str:
    return f"{(rnc or '').strip()}|{(reg or '').strip()}|{(rbs or '').strip()}"


def parse_object_key(key: str) -> Tuple[str, str, str]:
    parts = (key or "").split("|", 2)
    while len(parts) < 3:
        parts.append("")
    return parts[0], parts[1], parts[2]


def normalize_hour_bucket(value: object) -> dt.datetime:
    if isinstance(value, dt.datetime):
        return value.replace(minute=0, second=0, microsecond=0)
    if isinstance(value, dt.date):
        return dt.datetime.combine(value, dt.time(0))
    raise TypeError(f"Unsupported hour_bucket type: {type(value)!r}")


def build_bucket_index(
    rows: Sequence[pyodbc.Row],
) -> Dict[dt.datetime, Dict[str, Dict[str, float]]]:
    index: Dict[dt.datetime, Dict[str, Dict[str, float]]] = {}
    for row in rows:
        bucket = normalize_hour_bucket(row.hour_bucket)
        key = object_key(
            str(getattr(row, "RNC", "") or ""),
            str(getattr(row, "REG", "") or ""),
            str(getattr(row, "RBS", "") or ""),
        )
        index.setdefault(bucket, {})[key] = {
            c: float(getattr(row, c, 0) or 0) for c in METRIC_COLUMNS
        }
    return index


def fetch_iub_hourly_rows(cursor: pyodbc.Cursor, lookback_days: int) -> List[pyodbc.Row]:
    metric_select = ",\n                ".join(f"[{c}]" for c in METRIC_COLUMNS)
    sum_expr = ",\n                ".join(
        f"SUM(COALESCE([{col}], 0)) AS [{col}]" for col in METRIC_COLUMNS
    )
    sql = f"""
        WITH src AS (
            SELECT
                CAST([DATE_ID] AS DATE) AS [date_only],
                [HOUR_ID] AS [hour_of_day],
                DATEADD(
                    HOUR,
                    [HOUR_ID],
                    CAST(CAST([DATE_ID] AS DATE) AS DATETIME)
                ) AS hour_bucket,
                [RNC],
                [REG],
                [RBS],
                {metric_select}
            FROM {IUB_TABLE}
            WHERE CAST([DATE_ID] AS DATE) >= CAST(DATEADD(DAY, -?, GETDATE()) AS DATE)
        ),
        agg AS (
            SELECT
                hour_bucket,
                [RNC],
                [REG],
                [RBS],
                {sum_expr}
            FROM src
            GROUP BY hour_bucket, [RNC], [REG], [RBS]
        )
        SELECT *
        FROM agg
        ORDER BY hour_bucket DESC, [RNC], [REG], [RBS]
    """
    return cursor.execute(sql, lookback_days).fetchall()


def fetch_hour_rows_for_bucket(
    cursor: pyodbc.Cursor,
    bucket: dt.datetime,
) -> List[pyodbc.Row]:
    """Load one hour directly by DATE_ID + HOUR_ID (used when D-7 missing from lookback)."""
    metric_select = ",\n                ".join(f"[{c}]" for c in METRIC_COLUMNS)
    sum_expr = ",\n                ".join(
        f"SUM(COALESCE([{col}], 0)) AS [{col}]" for col in METRIC_COLUMNS
    )
    sql = f"""
        SELECT
            DATEADD(
                HOUR,
                [HOUR_ID],
                CAST(CAST([DATE_ID] AS DATE) AS DATETIME)
            ) AS hour_bucket,
            [RNC],
            [REG],
            [RBS],
            {sum_expr}
        FROM {IUB_TABLE}
        WHERE CAST([DATE_ID] AS DATE) = ?
          AND [HOUR_ID] = ?
        GROUP BY
            CAST([DATE_ID] AS DATE),
            [HOUR_ID],
            [RNC],
            [REG],
            [RBS]
    """
    return cursor.execute(sql, bucket.date(), bucket.hour).fetchall()


def fetch_table_date_span(cursor: pyodbc.Cursor) -> Tuple[object, object]:
    row = cursor.execute(
        f"""
        SELECT MIN(CAST([DATE_ID] AS DATE)), MAX(CAST([DATE_ID] AS DATE))
        FROM {IUB_TABLE}
        """
    ).fetchone()
    return (row[0], row[1]) if row else (None, None)


def resolve_latest_from_db(
    bucket_index: Dict[dt.datetime, Dict[str, Dict[str, float]]],
    clock_target: dt.datetime,
) -> dt.datetime:
    """Newest hour present in IUB_HRLY, preferring loaded data near expected lag."""
    if not bucket_index:
        raise RuntimeError("No hourly buckets in IUB_HRLY.")
    clock_target = normalize_hour_bucket(clock_target)
    available = sorted(bucket_index.keys(), reverse=True)
    window_start = clock_target - dt.timedelta(hours=8)
    window_end = clock_target + dt.timedelta(hours=1)
    in_window = [b for b in available if window_start <= b <= window_end]
    if in_window:
        return in_window[0]
    return available[0]


def get_recent_available_hours(
    bucket_index: Dict[dt.datetime, Dict[str, Dict[str, float]]],
    latest_bucket: dt.datetime,
    count: int = RECENT_HOURS_WINDOW,
) -> List[dt.datetime]:
    """Chronological list of the last `count` hours with data (oldest → newest)."""
    candidates = sorted((b for b in bucket_index if b <= latest_bucket), reverse=True)
    picked = list(reversed(candidates[:count]))
    return picked


@dataclass
class ReportContext:
    latest_hour: dt.datetime
    week_ago_hour: dt.datetime
    latest_map: Dict[str, Dict[str, float]]
    week_ago_map: Dict[str, Dict[str, float]]
    comparison_note: str
    bucket_index: Dict[dt.datetime, Dict[str, Dict[str, float]]]
    recent_hours: List[dt.datetime]
    clock_target_hour: dt.datetime


def enrich_alerts_with_timeline(
    alerts: Sequence[Dict[str, object]],
    bucket_index: Dict[dt.datetime, Dict[str, Dict[str, float]]],
    recent_hours: Sequence[dt.datetime],
) -> List[Dict[str, object]]:
    enriched: List[Dict[str, object]] = []
    for alert in alerts:
        row = dict(alert)
        key = object_key(
            str(row.get("rnc", "")),
            str(row.get("reg", "")),
            str(row.get("rbs", "")),
        )
        kpi = str(row.get("kpi", ""))
        series: List[Tuple[dt.datetime, float]] = []
        hour_hoh_pct: Dict[dt.datetime, float | None] = {}
        prev_val: float | None = None
        for hour in recent_hours:
            val = float(
                bucket_index.get(hour, {}).get(key, {}).get(kpi, 0.0) or 0.0
            )
            series.append((hour, val))
            if prev_val is not None:
                hour_hoh_pct[hour] = calc_hoh_delta_pct(val, prev_val)
            else:
                hour_hoh_pct[hour] = None
            prev_val = val
        row["hour_series"] = series
        row["hour_hoh_pct"] = hour_hoh_pct
        if recent_hours:
            row["last_hour_hoh_pct"] = hour_hoh_pct.get(recent_hours[-1])
        values = [v for _, v in series]
        if len(values) >= 3 and values[-1] > values[-2] > values[-3]:
            row["trend"] = "Rising"
            row["trend_icon"] = "↑↑"
        elif len(values) >= 2 and values[-1] > values[-2]:
            row["trend"] = "Increasing"
            row["trend_icon"] = "↑"
        elif len(values) >= 2 and values[-1] < values[-2]:
            row["trend"] = "Easing"
            row["trend_icon"] = "↓"
        else:
            row["trend"] = "Stable"
            row["trend_icon"] = "→"
        enriched.append(row)
    return enriched


def pick_baseline_bucket(
    bucket_index: Dict[dt.datetime, Dict[str, Dict[str, float]]],
    latest_bucket: dt.datetime,
    week_target: dt.datetime,
) -> Tuple[dt.datetime | None, Dict[str, Dict[str, float]], str]:
    week_target = normalize_hour_bucket(week_target)

    if bucket_index.get(week_target):
        return week_target, bucket_index[week_target], "D-7 same hour"

    same_calendar = [
        b
        for b in bucket_index
        if b.date() == week_target.date() and b.hour == week_target.hour
    ]
    if same_calendar:
        chosen = same_calendar[0]
        return chosen, bucket_index[chosen], "D-7 same hour (date match)"

    min_age = dt.timedelta(days=6)
    aged = [b for b in bucket_index if latest_bucket - b >= min_age]
    if aged:
        chosen = min(aged, key=lambda b: abs((b - week_target).total_seconds()))
        days_apart = (latest_bucket.date() - chosen.date()).days
        return (
            chosen,
            bucket_index[chosen],
            f"Closest baseline ~{days_apart}d before D (target D-7 was {week_target:%Y-%m-%d %H}:00)",
        )

    d1 = normalize_hour_bucket(latest_bucket - dt.timedelta(days=1))
    if bucket_index.get(d1):
        return d1, bucket_index[d1], "D-1 same hour (D-7 not in IUB_HRLY — weekly compare unavailable)"

    return None, {}, ""


def warehouse_span_days(min_date: object, max_date: object) -> int | None:
    if not min_date or not max_date:
        return None
    try:
        d0 = min_date if isinstance(min_date, dt.date) else min_date.date()
        d1 = max_date if isinstance(max_date, dt.date) else max_date.date()
        return (d1 - d0).days
    except (AttributeError, TypeError, ValueError):
        return None


def pick_intraday_baseline_bucket(
    bucket_index: Dict[dt.datetime, Dict[str, Dict[str, float]]],
    latest_bucket: dt.datetime,
) -> Tuple[dt.datetime | None, Dict[str, Dict[str, float]], str]:
    """Previous loaded hour on the same day (used when warehouse has no D-7 yet)."""
    older_same_day = sorted(
        (b for b in bucket_index if b.date() == latest_bucket.date() and b < latest_bucket),
        reverse=True,
    )
    if older_same_day:
        chosen = older_same_day[0]
        hours = int((latest_bucket - chosen).total_seconds() // 3600)
        return (
            chosen,
            bucket_index[chosen],
            f"Intraday (no D-7 in warehouse): D vs previous hour "
            f"{chosen:%H}:00 ({hours}h earlier, same day)",
        )

    earliest_same_day = sorted(
        b for b in bucket_index if b.date() == latest_bucket.date()
    )
    if len(earliest_same_day) >= 2 and earliest_same_day[0] < latest_bucket:
        chosen = earliest_same_day[0]
        return (
            chosen,
            bucket_index[chosen],
            f"Intraday (no D-7 in warehouse): D vs first hour of day {chosen:%H}:00",
        )

    return None, {}, ""


def build_hour_maps(
    rows: Sequence[pyodbc.Row],
    clock_target_hour: dt.datetime,
    cursor: pyodbc.Cursor | None = None,
) -> ReportContext:
    bucket_index = build_bucket_index(rows)
    clock_target_hour = normalize_hour_bucket(clock_target_hour)

    latest_bucket = resolve_latest_from_db(bucket_index, clock_target_hour)
    latest_map = bucket_index.get(latest_bucket, {})
    if not latest_map:
        available = sorted(bucket_index.keys(), reverse=True)
        raise RuntimeError(
            "No IUB hourly data for report hour. "
            f"Clock target={clock_target_hour:%Y-%m-%d %H}:00. "
            f"Available buckets: {[b.strftime('%Y-%m-%d %H:00') for b in available[:20]]}"
        )
    recent_hours = get_recent_available_hours(bucket_index, latest_bucket, RECENT_HOURS_WINDOW)

    week_ago_target_hour = normalize_hour_bucket(
        latest_bucket - dt.timedelta(days=7)
    )
    week_bucket, week_ago_map, baseline_mode = pick_baseline_bucket(
        bucket_index, latest_bucket, week_ago_target_hour
    )

    if (not week_ago_map) and cursor is not None:
        extra = fetch_hour_rows_for_bucket(cursor, week_ago_target_hour)
        if extra:
            for bucket, site_map in build_bucket_index(extra).items():
                bucket_index.setdefault(bucket, {}).update(site_map)
            week_bucket, week_ago_map, baseline_mode = pick_baseline_bucket(
                bucket_index, latest_bucket, week_ago_target_hour
            )

    if not week_ago_map:
        min_date, max_date = (None, None)
        span_days: int | None = None
        if cursor is not None:
            min_date, max_date = fetch_table_date_span(cursor)
            span_days = warehouse_span_days(min_date, max_date)

        use_intraday = ALLOW_INTRADAY_WHEN_NO_WEEKLY and (
            span_days is None or span_days < MIN_DAYS_FOR_WEEKLY_BASELINE
        )
        if use_intraday:
            week_bucket, week_ago_map, baseline_mode = pick_intraday_baseline_bucket(
                bucket_index, latest_bucket
            )

    if not week_ago_map:
        available = sorted(bucket_index.keys())
        raise RuntimeError(
            "Cannot compare D vs baseline: no D-7 and no earlier hour same day. "
            f"D={latest_bucket:%Y-%m-%d %H}:00, target D-7={week_ago_target_hour:%Y-%m-%d %H}:00. "
            f"Warehouse DATE_ID range: {min_date} .. {max_date} ({span_days}d span). "
            f"Buckets: {[b.strftime('%Y-%m-%d %H:00') for b in available]}"
        )

    week_resolved = week_bucket or week_ago_target_hour
    hours_label = ", ".join(h.strftime("%H:00") for h in recent_hours)
    db_note = ""
    if latest_bucket != clock_target_hour:
        db_note = (
            f"; latest loaded hour {latest_bucket:%H}:00 "
            f"(clock−{DATA_LAG_HOURS}h expected {clock_target_hour:%H}:00)"
        )

    comparison_note = (
        f"{baseline_mode} — D {latest_bucket:%Y-%m-%d %H}:00 vs "
        f"baseline {week_resolved:%Y-%m-%d %H}:00. "
        f"Last {len(recent_hours)} DB hour(s): {hours_label}{db_note}"
    )
    return ReportContext(
        latest_hour=latest_bucket,
        week_ago_hour=week_resolved,
        latest_map=latest_map,
        week_ago_map=week_ago_map,
        comparison_note=comparison_note,
        bucket_index=bucket_index,
        recent_hours=recent_hours,
        clock_target_hour=clock_target_hour,
    )


def calc_delta_percent(latest: float, baseline: float) -> float:
    """
    Percent change using the last loaded hour (D) as denominator:
    (latest - baseline) / latest * 100
    When D-7 baseline is 0, use absolute rise as effective Δ% for banding (2 / 4 / 8).
    """
    latest = float(latest)
    baseline = float(baseline)
    if latest <= 0:
        return 0.0
    if baseline <= 0:
        rise = latest - baseline
        return rise if rise >= MIN_ABSOLUTE_INCREASE else 0.0
    return ((latest - baseline) / latest) * 100.0


def calc_hoh_delta_pct(current: float, previous: float) -> float:
    """Hour-over-hour % change: (current - previous) / previous * 100."""
    current = float(current)
    previous = float(previous)
    if previous <= 0:
        return 100.0 if current > 0 else 0.0
    return ((current - previous) / previous) * 100.0


def passes_report_threshold(
    latest: float,
    baseline: float,
    delta_pct: float,
    *,
    min_delta_pct: float = REPORT_MIN_DELTA_PCT,
) -> bool:
    if delta_pct < min_delta_pct:
        return False
    if latest - baseline < MIN_ABSOLUTE_INCREASE:
        return False
    return True


def format_delta_percent(delta: float) -> str:
    return f"{delta:+.1f}%"


def severity_band_from_delta(delta: float) -> str:
    """Minor 2–4 %, Major 4–8 %, Critical ≥ 8 % (Normal < 2 % hidden)."""
    if delta >= BAND_CRITICAL_PCT:
        return "critical"
    if delta >= BAND_MAJOR_PCT:
        return "major"
    if delta >= BAND_MINOR_PCT:
        return "minor"
    return "normal"


def count_last_hour_sites_by_band(
    alerts: Sequence[Dict[str, object]],
) -> Tuple[int, int, int]:
    """Unique sites per band from last-hour alerts (worst KPI per site)."""
    counts = {"minor": 0, "major": 0, "critical": 0}
    by_site: Dict[str, Dict[str, object]] = {}
    for alert in alerts:
        if severity_band_from_delta(float(alert.get("delta", 0.0))) == "normal":
            continue
        site_key = object_key(
            str(alert.get("rnc", "")),
            str(alert.get("reg", "")),
            str(alert.get("rbs", "")),
        )
        prev = by_site.get(site_key)
        if not prev or float(alert.get("delta", 0.0)) > float(prev.get("delta", 0.0)):
            by_site[site_key] = alert
    for alert in by_site.values():
        band = severity_band_from_delta(float(alert.get("delta", 0.0)))
        if band in counts:
            counts[band] += 1
    return counts["minor"], counts["major"], counts["critical"]


def filter_display_alerts(
    alerts: Sequence[Dict[str, object]],
) -> List[Dict[str, object]]:
    """Regional table + Excel: Major and Critical only (Minor 2–4 % excluded)."""
    return [
        dict(a)
        for a in alerts
        if severity_band_from_delta(float(a.get("delta", 0.0))) in ("major", "critical")
    ]


def find_increases(
    latest_map: Dict[str, Dict[str, float]],
    week_ago_map: Dict[str, Dict[str, float]],
    *,
    min_delta_pct: float = REPORT_MIN_DELTA_PCT,
) -> List[Dict[str, object]]:
    alerts: List[Dict[str, object]] = []
    all_keys = sorted(set(latest_map.keys()) | set(week_ago_map.keys()))

    for key in all_keys:
        rnc, reg, rbs = parse_object_key(key)
        latest_vals = latest_map.get(key, {})
        week_ago_vals = week_ago_map.get(key, {})

        for col in METRIC_COLUMNS:
            baseline = float(week_ago_vals.get(col, 0.0))
            latest = float(latest_vals.get(col, 0.0))
            delta = calc_delta_percent(latest, baseline)
            if not passes_report_threshold(latest, baseline, delta, min_delta_pct=min_delta_pct):
                continue

            change_pct = delta
            abs_change = latest - baseline

            alert_row = {
                    "rnc": rnc,
                    "reg": reg,
                    "rbs": rbs,
                    "kpi": col,
                    "kpi_display": format_kpi_display(col),
                    "baseline": baseline,
                    "d_minus_7": baseline,
                    "latest": latest,
                    "abs_change": abs_change,
                    "delta": delta,
                    "change_pct": change_pct,
                }
            alert_row["severity"] = severity_band_from_delta(delta)
            alerts.append(alert_row)

    alerts.sort(
        key=lambda a: (
            -float(a.get("delta", 0.0)),
            str(a.get("reg", "")),
            str(a.get("rbs", "")),
            str(a.get("kpi", "")),
        )
    )
    return alerts


def derive_overall_status(
    alerts: Sequence[Dict[str, object]],
    regional_groups: Sequence[Dict[str, object]] | None = None,
) -> Tuple[str, str, str, str]:
    if not alerts:
        return (
            "HEALTHY",
            "#2e7d32",
            "#e8f5e9",
            "No issues",
        )

    regions = len(regional_groups) if regional_groups is not None else len(
        {str(a.get("reg", "")) for a in alerts}
    )
    critical_n = sum(
        1 for a in alerts if str(a.get("severity", "")).lower() == "critical"
    )
    if critical_n:
        return (
            "IMPACTED",
            "#c62828",
            "#ffebee",
            f"{len(alerts)} sites · {regions} regions",
        )
    return (
        "ATTENTION",
        "#ef6c00",
        "#fff3e0",
        f"{len(alerts)} sites · {regions} regions",
    )


def count_by_severity(alerts: Sequence[Dict[str, object]]) -> Tuple[int, int, int]:
    critical = sum(1 for a in alerts if str(a.get("severity", "")).lower() == "critical")
    major = sum(
        1
        for a in alerts
        if str(a.get("severity", "")).lower() == "major"
    )
    minor = sum(1 for a in alerts if str(a.get("severity", "")).lower() == "minor")
    return critical, major, minor


def filter_critical_alerts(alerts: Sequence[Dict[str, object]]) -> List[Dict[str, object]]:
    return [
        dict(a)
        for a in alerts
        if str(a.get("severity", "")).lower() == "critical"
    ]


def related_note_for_alert(alert: Dict[str, object], group: Dict[str, object]) -> str:
    """Explain how this row links to others in the same region."""
    rbs = str(alert.get("rbs", ""))
    notes: List[str] = []
    if rbs in group.get("both_kpis_rbs", []):
        other_kpis = [
            format_kpi_display(str(a.get("kpi", "")))
            for a in group.get("alerts", [])
            if str(a.get("rbs", "")) == rbs and str(a.get("kpi", "")) != str(alert.get("kpi", ""))
        ]
        if other_kpis:
            notes.append(f"Same RBS also critical: {', '.join(sorted(set(other_kpis)))}")
    peer_rbs = group.get("peer_rbs_same_rnc", {}).get(rbs, [])
    if peer_rbs:
        notes.append(f"Same RNC, other critical RBS: {', '.join(peer_rbs)}")
    reg_peers = int(group.get("rbs_count", 0)) - 1
    if reg_peers > 0 and not notes:
        notes.append(f"{reg_peers} other RBS critical in this region")
    return "; ".join(notes) if notes else "Regional cluster"


def build_regional_groups(alerts: Sequence[Dict[str, object]]) -> List[Dict[str, object]]:
    by_reg: Dict[str, List[Dict[str, object]]] = {}
    for alert in alerts:
        reg = str(alert.get("reg") or "").strip() or "Unknown REG"
        by_reg.setdefault(reg, []).append(dict(alert))

    groups: List[Dict[str, object]] = []
    for reg in sorted(by_reg.keys()):
        items = sorted(
            by_reg[reg],
            key=lambda a: (
                -float(a.get("delta", 0.0)),
                str(a.get("rbs", "")),
                str(a.get("kpi", "")),
            ),
        )
        rncs = sorted({str(a.get("rnc", "")).strip() for a in items if str(a.get("rnc", "")).strip()})
        rbs_set = sorted({str(a.get("rbs", "")).strip() for a in items if str(a.get("rbs", "")).strip()})

        rbs_kpis: Dict[str, set[str]] = {}
        for a in items:
            rbs = str(a.get("rbs", "")).strip()
            rbs_kpis.setdefault(rbs, set()).add(str(a.get("kpi", "")))
        both_kpis_rbs = sorted(rbs for rbs, kpis in rbs_kpis.items() if len(kpis) >= 2)

        peer_rbs_same_rnc: Dict[str, List[str]] = {}
        by_rnc_rbs: Dict[str, List[str]] = {}
        for a in items:
            rnc = str(a.get("rnc", "")).strip()
            rbs = str(a.get("rbs", "")).strip()
            by_rnc_rbs.setdefault(rnc, [])
            if rbs and rbs not in by_rnc_rbs[rnc]:
                by_rnc_rbs[rnc].append(rbs)
        for rnc, rbs_list in by_rnc_rbs.items():
            if len(rbs_list) < 2:
                continue
            for rbs in rbs_list:
                peer_rbs_same_rnc[rbs] = sorted(x for x in rbs_list if x != rbs)

        kpi_counts: Dict[str, int] = {}
        for a in items:
            label = str(a.get("kpi_display", a.get("kpi", "")))
            kpi_counts[label] = kpi_counts.get(label, 0) + 1

        summary_parts = [
            f"{len(items)} signal(s) on {len(rbs_set)} RBS",
        ]
        if len(rncs) == 1:
            summary_parts.append(f"RNC {rncs[0]}")
        elif rncs:
            summary_parts.append(f"RNCs: {', '.join(rncs)}")
        if both_kpis_rbs:
            summary_parts.append(
                "Both KPIs on: " + ", ".join(both_kpis_rbs)
            )
        kpi_breakdown = ", ".join(f"{k}={v}" for k, v in sorted(kpi_counts.items()))
        if kpi_breakdown:
            summary_parts.append(kpi_breakdown)

        enriched: List[Dict[str, object]] = []
        group_stub = {
            "both_kpis_rbs": both_kpis_rbs,
            "peer_rbs_same_rnc": peer_rbs_same_rnc,
            "rbs_count": len(rbs_set),
            "alerts": items,
        }
        for a in items:
            row = dict(a)
            row["related"] = related_note_for_alert(row, group_stub)
            enriched.append(row)

        groups.append(
            {
                "reg": reg,
                "rncs": rncs,
                "alerts": enriched,
                "rbs_count": len(rbs_set),
                "signal_count": len(items),
                "both_kpis_rbs": both_kpis_rbs,
                "kpi_counts": kpi_counts,
                "related_summary": "; ".join(summary_parts),
                "max_delta": max(float(a.get("delta", 0.0)) for a in items),
            }
        )

    groups.sort(key=lambda g: (-float(g.get("max_delta", 0.0)), str(g.get("reg", ""))))
    return groups


def prepare_report_alerts(all_alerts: Sequence[Dict[str, object]]) -> Tuple[List[Dict[str, object]], List[Dict[str, object]]]:
    """Ranked list (Δ % ≥ REPORT_MIN_DELTA_PCT on last hour) and regional groups."""
    ranked = sorted(
        list(all_alerts),
        key=lambda a: (
            -float(a.get("delta", 0.0)),
            str(a.get("reg", "")),
            str(a.get("rbs", "")),
        ),
    )
    return ranked, build_regional_groups(ranked)


def severity_styles(severity: str) -> Tuple[str, str, str]:
    sev = severity.lower()
    if sev == "critical":
        return "CRITICAL", "#c62828", "#ffebee"
    if sev == "major":
        return "MAJOR", "#ef6c00", "#fff3e0"
    if sev == "minor":
        return "MINOR", "#f9a825", "#fffde7"
    return "INFO", "#546e7a", "#eceff1"


def flatten_regional_for_preview(
    regional_groups: Sequence[Dict[str, object]],
    max_rows: int = EMAIL_PREVIEW_ROWS,
) -> List[Dict[str, object]]:
    flat: List[Dict[str, object]] = []
    for group in regional_groups:
        for alert in group.get("alerts", []):
            flat.append(alert)
            if len(flat) >= max_rows:
                return flat
    return flat


def format_alert_body(
    latest_hour: dt.datetime,
    week_ago_hour: dt.datetime,
    report_alerts: Sequence[Dict[str, object]],
    regional_groups: Sequence[Dict[str, object]],
    comparison_note: str,
    all_alerts: Sequence[Dict[str, object]] | None = None,
    recent_hours: Sequence[dt.datetime] | None = None,
) -> str:
    status_label, _, _, status_desc = derive_overall_status(report_alerts, regional_groups)
    _, major, minor = count_by_severity(all_alerts or report_alerts)

    lines = [
        f"IUB Performance Dashboard (last hour Δ ≥ {REPORT_MIN_DELTA_PCT:.0f}%, ranked)",
        f"Status: {status_label} — {status_desc}",
        "",
        f"Latest DB hour (D): {latest_hour:%Y-%m-%d %H}:00",
        f"Baseline hour: {week_ago_hour:%Y-%m-%d %H}:00",
        f"Comparison: {comparison_note}",
        f"Metrics: {', '.join(format_kpi_display(c) for c in METRIC_COLUMNS)}",
        "",
        f"Critical signals: {len(report_alerts)} | Regions: {len(regional_groups)}",
    ]
    if recent_hours:
        lines.insert(
            8,
            "TX hour window: "
            + ", ".join(h.strftime("%Y-%m-%d %H:00") for h in recent_hours),
        )
    lines.append(
        f"Threshold: Δ % ≥ {REPORT_MIN_DELTA_PCT:.0f}% and "
        f"absolute increase ≥ {MIN_ABSOLUTE_INCREASE:.0f} on last DB hour"
    )
    lines.append("")

    if regional_groups:
        for group in regional_groups:
            lines.append(f"=== REGION: {group['reg']} ===")
            lines.append(f"Related: {group['related_summary']}")
            lines.append("RNC | RBS | KPI | Baseline | D | Delta % | Related")
            for a in group.get("alerts", []):
                lines.append(
                    f"{a.get('rnc', '')} | {a.get('rbs', '')} | "
                    f"{a.get('kpi_display', a['kpi'])} | "
                    f"{a['d_minus_7']:.0f} | {a['latest']:.0f} | {format_delta_percent(float(a['delta']))} | "
                    f"{a.get('related', '')}"
                )
            lines.append("")
    else:
        lines.append("No critical increases vs last week.")

    lines.extend(
        [
            "",
            "Generated automatically by",
            "Core Performance Team,",
            "YAS-Huawei MS",
        ]
    )
    return "\n".join(lines)


def _email_theme_css() -> str:
    """Light/dark aware styles for mail clients (Gmail, Outlook, Apple Mail)."""
    return """
    :root { color-scheme: light dark; supported-color-schemes: light dark; }
    body, .email-body { margin: 0 !important; padding: 0 !important; }
    .email-body { background-color: #eef2f6 !important; text-align: left !important; }
    .email-card {
      background-color: #ffffff !important;
      border: 1px solid #dfe5ec !important;
      border-radius: 10px !important;
      width: 100% !important;
      max-width: 100% !important;
    }
    .email-header { background-color: #004d40 !important; }
    .email-header-title { color: #ffffff !important; }
    .email-header-sub { color: #b2dfdb !important; }
    .email-header-meta { color: #80cbc4 !important; }
    .panel-meta {
      background-color: #f8fafc !important;
      border: 1px solid #e3eaf2 !important;
    }
    .panel-footer {
      background-color: #fafbfc !important;
      border-top: 1px solid #eceff1 !important;
    }
    .text-primary { color: #263238 !important; }
    .text-secondary { color: #455a64 !important; }
    .text-muted { color: #607d8b !important; }
    .text-footer { color: #78909c !important; }
    .region-block { border: 1px solid #e3eaf2 !important; }
    .region-block table { width: 100% !important; }
    .region-head {
      background-color: #e8f5e9 !important;
      border-bottom: 1px solid #c8e6c9 !important;
    }
    .region-title { color: #1b5e20 !important; }
    .region-summary { color: #33691e !important; }
    .table-head { background-color: #f1f5f9 !important; }
    .table-head th {
      color: #546e7a !important;
      text-align: left !important;
      padding: 6px 8px !important;
    }
    .table-row td {
      border-bottom: 1px solid #eceff1 !important;
      color: #37474f !important;
      text-align: left !important;
      padding: 6px 8px !important;
    }
    .table-row .related { color: #455a64 !important; }
    .summary-card { border: 1px solid #e0e0e0 !important; border-radius: 8px !important; }
    .summary-card .label { color: #455a64 !important; }
    .card-critical { background-color: #ffebee !important; }
    .card-critical .count { color: #c62828 !important; }
    .card-regions { background-color: #e3f2fd !important; }
    .card-regions .count { color: #1565c0 !important; }
    .card-rbs { background-color: #f3e5f5 !important; }
    .card-rbs .count { color: #6a1b9a !important; }
    .status-impacted { background-color: #ffebee !important; border-left-color: #c62828 !important; }
    .status-impacted .status-title { color: #c62828 !important; }
    .status-healthy { background-color: #e8f5e9 !important; border-left-color: #2e7d32 !important; }
    .status-healthy .status-title { color: #2e7d32 !important; }
    .status-attention { background-color: #fff3e0 !important; border-left-color: #ef6c00 !important; }
    .status-attention .status-title { color: #ef6c00 !important; }
    .dash-hero { background: linear-gradient(135deg, #004d40 0%, #00695c 100%) !important; }
    .dash-title { color: #fff !important; font-size: 22px !important; font-weight: 700 !important; }
    .dash-sub { color: #b2dfdb !important; font-size: 12px !important; }
    .dash-kpi { background-color: #ffffff !important; border: 1px solid #e0e7ef !important;
      border-radius: 10px !important; text-align: left !important; padding: 12px 10px !important; }
    .dash-kpi-val { font-size: 26px !important; font-weight: 800 !important; color: #1a237e !important; }
    .dash-kpi-lbl { font-size: 10px !important; color: #607d8b !important; text-transform: uppercase !important; }
    .leaderboard { border-collapse: collapse !important; width: 100% !important; }
    .leaderboard th { background-color: #1a237e !important; color: #fff !important;
      font-size: 10px !important; padding: 10px 6px !important; }
    .leaderboard td { padding: 10px 6px !important; border-bottom: 1px solid #eceff1 !important;
      vertical-align: top !important; font-size: 11px !important; }
    .rank-num { font-weight: 800 !important; color: #1a237e !important; font-size: 14px !important; }
    .rank-bar-wrap { background: #eceff1 !important; border-radius: 4px !important; height: 6px !important; }
    .rank-bar { background: #c62828 !important; border-radius: 4px !important; height: 6px !important; }
    .hr-val { font-weight: 700 !important; font-size: 13px !important; }
    .hoh-pct { font-size: 9px !important; color: #ef6c00 !important; margin-top: 2px !important; }
    .hour-col-latest { background-color: #fff8e1 !important; }
    .sev-pill { display: inline-block !important; padding: 3px 8px !important;
      border-radius: 10px !important; font-size: 9px !important; font-weight: 700 !important; }
    .badge-multi { background-color: #ffcdd2 !important; color: #b71c1c !important; }
    .empty-state { color: #607d8b !important; }
    .hour-col-latest { background-color: #fff8e1 !important; font-weight: 700 !important; }
    .tx-queue-table { border: 1px solid #e3eaf2 !important; border-radius: 8px !important; }
    .tx-queue-table th { background-color: #1a237e !important; color: #ffffff !important; }
    .tx-queue-table td { font-size: 11px !important; border-bottom: 1px solid #eceff1 !important; }
    .trend-rising { color: #c62828 !important; font-weight: 700 !important; }
    .trend-up { color: #ef6c00 !important; font-weight: 700 !important; }
    .badge-d { background-color: #1a237e !important; color: #fff !important; }

    @media (prefers-color-scheme: dark) {
      .email-body { background-color: #0f1419 !important; }
      .email-card {
        background-color: #1a2332 !important;
        border-color: #2d3a4d !important;
      }
      .email-header { background-color: #00695c !important; }
      .panel-meta {
        background-color: #232f3e !important;
        border-color: #2d3a4d !important;
      }
      .panel-footer {
        background-color: #1e2836 !important;
        border-top-color: #2d3a4d !important;
      }
      .text-primary { color: #e8edf4 !important; }
      .text-secondary { color: #c5d0de !important; }
      .text-muted { color: #9aa8b8 !important; }
      .text-footer { color: #8b99a8 !important; }
      .region-block { border-color: #2d3a4d !important; }
      .region-head {
        background-color: #1e3a29 !important;
        border-bottom-color: #2d4a36 !important;
      }
      .region-title { color: #a5d6a7 !important; }
      .region-summary { color: #81c784 !important; }
      .table-head { background-color: #232f3e !important; }
      .table-head th { color: #9aa8b8 !important; }
      .table-row td {
        border-bottom-color: #2d3a4d !important;
        color: #dce4ed !important;
      }
      .table-row .related { color: #9aa8b8 !important; }
      .summary-card { border-color: #3d4f63 !important; }
      .summary-card .label { color: #b0bec5 !important; }
      .card-critical { background-color: #3e2723 !important; }
      .card-critical .count { color: #ef9a9a !important; }
      .card-regions { background-color: #1a2a3d !important; }
      .card-regions .count { color: #90caf9 !important; }
      .card-rbs { background-color: #2a1f33 !important; }
      .card-rbs .count { color: #ce93d8 !important; }
      .status-impacted { background-color: #3e2723 !important; border-left-color: #ef5350 !important; }
      .status-impacted .status-title { color: #ef9a9a !important; }
      .status-healthy { background-color: #1b3324 !important; border-left-color: #66bb6a !important; }
      .status-healthy .status-title { color: #a5d6a7 !important; }
      .status-attention { background-color: #3e2723 !important; border-left-color: #ffb74d !important; }
      .status-attention .status-title { color: #ffcc80 !important; }
      .dash-kpi { background-color: #232f3e !important; border-color: #2d3a4d !important; }
      .dash-kpi-val { color: #90caf9 !important; }
      .dash-kpi-lbl { color: #9aa8b8 !important; }
      .leaderboard th { background-color: #283593 !important; }
      .leaderboard td { border-bottom-color: #2d3a4d !important; color: #dce4ed !important; }
      .rank-num { color: #90caf9 !important; }
      .rank-bar-wrap { background: #2d3a4d !important; }
      .hour-col-latest { background-color: #3e3a20 !important; }
      .badge-multi { background-color: #5d2a2a !important; color: #ffcdd2 !important; }
      .empty-state { color: #9aa8b8 !important; }
      .hour-col-latest { background-color: #3e3a20 !important; }
      .tx-queue-table { border-color: #2d3a4d !important; }
      .tx-queue-table th { background-color: #283593 !important; }
      .tx-queue-table td { border-bottom-color: #2d3a4d !important; color: #dce4ed !important; }
    }

    [data-ogsc] .email-body,
    [data-ogsb] .email-body { background-color: #0f1419 !important; }
    [data-ogsc] .email-card,
    [data-ogsb] .email-card {
      background-color: #1a2332 !important;
      border-color: #2d3a4d !important;
    }
    [data-ogsc] .text-primary,
    [data-ogsb] .text-primary { color: #e8edf4 !important; }
    [data-ogsc] .text-secondary,
    [data-ogsb] .text-secondary { color: #c5d0de !important; }
    [data-ogsc] .table-row td,
    [data-ogsb] .table-row td { color: #dce4ed !important; }
    """


def _status_css_class(status_label: str) -> str:
    if status_label == "HEALTHY":
        return "status-healthy"
    if status_label == "ATTENTION":
        return "status-attention"
    return "status-impacted"


def _summary_card_html(label: str, count: int, card_class: str) -> str:
    return f"""
      <td width="33%" style="padding:6px;">
        <table width="100%" cellpadding="0" cellspacing="0"
               class="summary-card {card_class}"
               style="border-radius:8px;">
          <tr>
            <td style="padding:14px 10px;text-align:center;">
              <div class="count" style="font-size:22px;font-weight:700;line-height:1;">{count}</div>
              <div class="label" style="font-size:11px;margin-top:6px;font-weight:600;">
                {html.escape(label)}
              </div>
            </td>
          </tr>
        </table>
      </td>
    """


def _enrich_regional_groups_timeline(
    regional_groups: Sequence[Dict[str, object]],
    timeline_alerts: Sequence[Dict[str, object]],
) -> List[Dict[str, object]]:
    enriched_map = {
        (str(a.get("reg", "")), str(a.get("rbs", "")), str(a.get("kpi", ""))): a
        for a in timeline_alerts
    }
    result: List[Dict[str, object]] = []
    for group in regional_groups:
        g = dict(group)
        g["alerts"] = [
            enriched_map.get(
                (str(a.get("reg", "")), str(a.get("rbs", "")), str(a.get("kpi", ""))),
                dict(a),
            )
            for a in group.get("alerts", [])
        ]
        result.append(g)
    return result


def _region_alert_rows_html(
    alerts: Sequence[Dict[str, object]],
    recent_hours: Sequence[dt.datetime],
    latest_hour: dt.datetime,
) -> str:
    rows: List[str] = []
    for a in alerts:
        series = {h: v for h, v in a.get("hour_series", [])}
        hoh_map = a.get("hour_hoh_pct") or {}
        hour_cells = [
            _hour_value_cell(
                h,
                float(series.get(h, 0.0)),
                hoh_map.get(h),
                latest_hour,
            )
            for h in recent_hours
        ]
        rows.append(
            f"""
            <tr class="table-row">
              <td>{html.escape(str(a.get('rnc', '')))}</td>
              <td style="font-weight:600;">{html.escape(str(a.get('rbs', '')))}</td>
              <td>{html.escape(str(a.get('kpi_display', a.get('kpi', ''))))}</td>
              {''.join(hour_cells)}
            </tr>
            """
        )
    return "".join(rows)


def _regional_sections_html(
    regional_groups: Sequence[Dict[str, object]],
    recent_hours: Sequence[dt.datetime],
    latest_hour: dt.datetime,
) -> str:
    if not regional_groups:
        return """
          <p class="empty-state" style="padding:16px;text-align:center;font-size:13px;">
            Clear
          </p>
        """

    hour_headers = "".join(
        f"<th>{html.escape(h.strftime('%H:00'))}"
        f"{' (D)' if h == latest_hour else ''}</th>"
        for h in recent_hours
    )

    sections: List[str] = []
    for group in regional_groups:
        reg = html.escape(str(group.get("reg", "")))
        reg_alerts = sorted(
            group.get("alerts", []),
            key=lambda a: (
                -float(a.get("delta", 0.0)),
                str(a.get("rbs", "")),
                str(a.get("kpi", "")),
            ),
        )
        if not reg_alerts:
            continue
        rbs_count = len(
            {str(a.get("rbs", "")).strip() for a in reg_alerts if str(a.get("rbs", "")).strip()}
        )

        sections.append(
            f"""
          <div class="region-block" style="margin-bottom:18px;border-radius:8px;overflow:hidden;">
            <div class="region-head" style="padding:8px 10px;text-align:left;">
              <div class="region-title" style="font-size:15px;font-weight:700;">
                {reg} · {rbs_count} sites
              </div>
            </div>
            <table role="presentation" width="100%" cellpadding="0" cellspacing="0">
              <tr class="table-head">
                <th>RNC</th>
                <th>RBS</th>
                <th>KPI</th>
                {hour_headers}
              </tr>
              {_region_alert_rows_html(reg_alerts, recent_hours, latest_hour)}
            </table>
          </div>
            """
        )
    return "".join(sections)


def _hour_value_cell(
    hour: dt.datetime,
    value: float,
    hoh_pct: float | None,
    latest_hour: dt.datetime,
) -> str:
    is_d = hour == latest_hour
    cls = "hour-col-latest" if is_d else ""
    hoh_html = ""
    if hoh_pct is not None:
        hoh_html = (
            f"<div class='hoh-pct'>{html.escape(format_delta_percent(hoh_pct))}</div>"
        )
    d_tag = (
        "<div style='font-size:8px;font-weight:700;color:#1a237e;'>D</div>"
        if is_d
        else ""
    )
    return (
        f"<td align='left' class='{cls}'>"
        f"{d_tag}<div class='hr-val'>{value:.0f}</div>{hoh_html}</td>"
    )


def _dashboard_kpi_strip(
    latest_hour: dt.datetime,
    region_count: int,
    band_counts: Tuple[int, int, int],
) -> str:
    minor_n, major_n, critical_n = band_counts
    total_n = minor_n + major_n + critical_n

    def _band_cell(count: int, label: str, dot_color: str, width: str = "14%") -> str:
        return f"""
          <td width="{width}" class="dash-kpi">
            <div class="dash-kpi-val">{count}</div>
            <div class="dash-kpi-lbl" style="text-transform:none;">
              <span style="display:inline-block;width:8px;height:8px;border-radius:50%;
                           background:{dot_color};margin-right:4px;vertical-align:middle;"></span>
              {html.escape(label)}
            </div>
          </td>
        """

    return f"""
      <table role="presentation" width="100%" cellpadding="0" cellspacing="0">
        <tr>
          <td width="12%" class="dash-kpi">
            <div class="dash-kpi-val">{latest_hour.strftime('%H:00')}</div>
            <div class="dash-kpi-lbl">Hour</div>
          </td>
          <td width="13%" class="dash-kpi">
            <div class="dash-kpi-val">{total_n}</div>
            <div class="dash-kpi-lbl">Total sites</div>
          </td>
          {_band_cell(minor_n, "Minor (2 – 4 %)", "#f9a825")}
          {_band_cell(major_n, "Major (4 – 8 %)", "#ef6c00")}
          {_band_cell(critical_n, "Critical (≥ 8 %)", "#c62828")}
          <td width="12%" class="dash-kpi">
            <div class="dash-kpi-val">{region_count}</div>
            <div class="dash-kpi-lbl">Regions</div>
          </td>
        </tr>
      </table>
    """


def build_status_html(
    latest_hour: dt.datetime,
    week_ago_hour: dt.datetime,
    comparison_note: str,
    report_alerts: Sequence[Dict[str, object]],
    regional_groups: Sequence[Dict[str, object]],
    *,
    band_counts: Tuple[int, int, int] = (0, 0, 0),
    bucket_index: Dict[dt.datetime, Dict[str, Dict[str, float]]] | None = None,
    recent_hours: Sequence[dt.datetime] | None = None,
    clock_target_hour: dt.datetime | None = None,
) -> str:
    status_label, _, _, status_desc = derive_overall_status(report_alerts, regional_groups)
    status_class = _status_css_class(status_label)
    region_count = len(regional_groups)
    theme_css = _email_theme_css()
    recent = list(recent_hours or [latest_hour])
    hours_label = ", ".join(h.strftime("%H:00") for h in recent)
    groups_for_html = list(regional_groups)
    if bucket_index:
        timeline_alerts = enrich_alerts_with_timeline(
            report_alerts, bucket_index, recent
        )
        groups_for_html = _enrich_regional_groups_timeline(
            regional_groups, timeline_alerts
        )
    regional_html = _regional_sections_html(groups_for_html, recent, latest_hour)
    kpi_strip = _dashboard_kpi_strip(latest_hour, region_count, band_counts)
    clock_line = ""
    if clock_target_hour and clock_target_hour != latest_hour:
        clock_line = f" · clock {clock_target_hour:%H}:00"

    return f"""<!DOCTYPE html>
<html lang="en" xmlns="http://www.w3.org/1999/xhtml">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <meta name="color-scheme" content="light dark">
  <meta name="supported-color-schemes" content="light dark">
  <title>IUB Interface Health Check</title>
  <style type="text/css">
    {theme_css}
  </style>
</head>
<body class="email-body" style="margin:0;padding:0;background-color:#eef2f6;font-family:Segoe UI,Arial,Helvetica,sans-serif;text-align:left;">
  <table role="presentation" class="email-body" width="100%" cellpadding="0" cellspacing="0"
         style="background-color:#eef2f6;margin:0;padding:0;">
    <tr>
      <td align="left" style="padding:8px 10px;margin:0;">
        <table role="presentation" class="email-card" width="100%" cellpadding="0" cellspacing="0"
               style="width:100%;max-width:100%;background-color:#ffffff;border-radius:10px;
                      overflow:hidden;border:1px solid #dfe5ec;">

          <tr>
            <td class="dash-hero email-header" style="padding:14px 12px;text-align:left;">
              <div class="dash-title">IUB Health · {latest_hour:%Y-%m-%d %H}:00</div>
              <div class="dash-sub" style="margin-top:6px;">
                Huawei MS
              </div>
            </td>
          </tr>

          <tr>
            <td style="padding:10px 12px;text-align:left;">
              <table role="presentation" width="100%" cellpadding="0" cellspacing="0"
                     class="{status_class}"
                     style="border-left:5px solid;border-radius:8px;">
                <tr>
                  <td style="padding:10px 12px;text-align:left;">
                    <div class="status-title" style="font-size:22px;font-weight:700;">
                      {html.escape(status_label)}
                    </div>
                    <div class="text-secondary" style="font-size:13px;margin-top:6px;line-height:1.4;">
                      {status_desc}
                    </div>
                  </td>
                </tr>
              </table>
            </td>
          </tr>

          <tr>
            <td style="padding:6px 12px;text-align:left;">
              <table role="presentation" width="100%" cellpadding="0" cellspacing="0"
                     class="panel-meta" style="border-radius:8px;">
                <tr>
                  <td class="text-secondary" style="padding:8px 10px;font-size:12px;line-height:1.5;text-align:left;">
                    D {latest_hour:%Y-%m-%d %H}:00 · Base {week_ago_hour:%Y-%m-%d %H}:00{html.escape(clock_line)}<br>
                    Last {len(recent)} DB hour(s): {html.escape(hours_label)}
                  </td>
                </tr>
              </table>
            </td>
          </tr>

          <tr>
            <td style="padding:8px 12px;text-align:left;">
              {kpi_strip}
            </td>
          </tr>

          <tr>
            <td style="padding:8px 12px;text-align:left;">
              <div class="text-primary" style="font-size:14px;font-weight:700;margin-bottom:8px;text-align:left;">
                By region
              </div>
              {regional_html}
            </td>
          </tr>

          <tr>
            <td class="panel-footer" style="padding:10px 12px;text-align:left;">
              <div class="text-footer" style="font-size:12px;line-height:1.6;">
                YAS Huawei MS
              </div>
            </td>
          </tr>

        </table>
      </td>
    </tr>
  </table>
</body>
</html>"""


def day_hour_range(latest_hour: dt.datetime) -> List[dt.datetime]:
    """Hours 00:00 through latest loaded hour on the same calendar day."""
    base = latest_hour.replace(hour=0, minute=0, second=0, microsecond=0)
    return [base + dt.timedelta(hours=i) for i in range(latest_hour.hour + 1)]


def build_dl_day_rows(
    bucket_index: Dict[dt.datetime, Dict[str, Dict[str, float]]],
    latest_hour: dt.datetime,
    report_alerts: Sequence[Dict[str, object]] | None = None,
) -> Tuple[List[dt.datetime], List[Tuple[str, str, str, List[float], float]]]:
    """Iub_rejection_DL per hour for alert sites; sorted by D hour value desc."""
    day_hours = day_hour_range(latest_hour)
    keys: List[str] = []
    seen: set[str] = set()
    if report_alerts:
        for alert in report_alerts:
            if str(alert.get("kpi", "")) != DL_METRIC:
                continue
            key = object_key(
                str(alert.get("rnc", "")),
                str(alert.get("reg", "")),
                str(alert.get("rbs", "")),
            )
            if key not in seen:
                seen.add(key)
                keys.append(key)
    else:
        day = latest_hour.date()
        for bucket, site_map in bucket_index.items():
            if bucket.date() == day and bucket <= latest_hour:
                for key in site_map:
                    if key not in seen:
                        seen.add(key)
                        keys.append(key)

    rows: List[Tuple[str, str, str, List[float], float]] = []
    for key in keys:
        rnc, reg, rbs = parse_object_key(key)
        vals = [
            float(
                bucket_index.get(h, {}).get(key, {}).get(DL_METRIC, 0.0) or 0.0
            )
            for h in day_hours
        ]
        latest_val = vals[-1] if vals else 0.0
        rows.append((reg, rnc, rbs, vals, latest_val))

    rows.sort(key=lambda x: (-x[4], x[0], x[2]))
    return day_hours, rows


def _unique_dl_alerts(
    alerts: Sequence[Dict[str, object]],
) -> List[Dict[str, object]]:
    """One row per RBS (DL only), highest latest value kept."""
    by_rbs: Dict[str, Dict[str, object]] = {}
    for alert in alerts:
        if str(alert.get("kpi", "")) != DL_METRIC:
            continue
        rbs = str(alert.get("rbs", "")).strip()
        if not rbs:
            continue
        prev = by_rbs.get(rbs)
        if not prev or float(alert.get("latest", 0)) > float(prev.get("latest", 0)):
            by_rbs[rbs] = dict(alert)
    return sorted(
        by_rbs.values(),
        key=lambda a: (-float(a.get("latest", 0)), str(a.get("rbs", ""))),
    )


def _region_sites_lines(group: Dict[str, object], *, dl_only: bool = True) -> str:
    """Unique related RBS in region, comma-separated."""
    alerts = list(group.get("alerts", []))
    if dl_only:
        unique = _unique_dl_alerts(alerts)
    else:
        by_rbs: Dict[str, Dict[str, object]] = {}
        for alert in alerts:
            rbs = str(alert.get("rbs", "")).strip()
            if not rbs:
                continue
            prev = by_rbs.get(rbs)
            if not prev or float(alert.get("latest", 0)) > float(prev.get("latest", 0)):
                by_rbs[rbs] = dict(alert)
        unique = sorted(
            by_rbs.values(),
            key=lambda a: (-float(a.get("latest", 0)), str(a.get("rbs", ""))),
        )
    return " , ".join(str(a.get("rbs", "")).strip() for a in unique if str(a.get("rbs", "")).strip())


_XL_THIN = Side(style="thin", color="000000")
_XL_BORDER = Border(left=_XL_THIN, right=_XL_THIN, top=_XL_THIN, bottom=_XL_THIN)
_XL_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
_XL_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
_XL_HEADER = Font(bold=True)


def _format_excel_table(
    ws,
    *,
    header_row: int,
    last_row: int,
    last_col: int,
    align: str = "center",
) -> None:
    cell_align = _XL_LEFT if align == "left" else _XL_CENTER
    for row_idx in range(header_row, last_row + 1):
        for col_idx in range(1, last_col + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.border = _XL_BORDER
            cell.alignment = cell_align
            if row_idx == header_row:
                cell.font = _XL_HEADER
    for col_idx in range(1, last_col + 1):
        letter = get_column_letter(col_idx)
        max_len = 0
        for row_idx in range(header_row, last_row + 1):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val is None:
                continue
            for part in str(val).split("\n"):
                max_len = max(max_len, len(part))
        ws.column_dimensions[letter].width = min(max(10, max_len + 2), 18)


def build_excel_attachment(
    latest_hour: dt.datetime,
    week_ago_hour: dt.datetime,
    comparison_note: str,
    report_alerts: Sequence[Dict[str, object]],
    regional_groups: Sequence[Dict[str, object]],
    *,
    band_counts: Tuple[int, int, int] = (0, 0, 0),
    bucket_index: Dict[dt.datetime, Dict[str, Dict[str, float]]] | None = None,
    recent_hours: Sequence[dt.datetime] | None = None,
) -> Tuple[str, bytes]:
    wb = Workbook()
    ws_dl = wb.active
    ws_dl.title = "IUB DL"

    minor_n, major_n, critical_n = band_counts
    total_n = minor_n + major_n + critical_n
    ws_dl.append(
        [
            "Total sites",
            total_n,
            "Minor (2–4 %)",
            minor_n,
            "Major (4–8 %)",
            major_n,
            "Critical (≥ 8 %)",
            critical_n,
        ]
    )

    dl_alerts = [a for a in report_alerts if str(a.get("kpi", "")) == DL_METRIC]

    if not bucket_index:
        ws_dl.append(["No hourly data loaded"])
        _format_excel_table(ws_dl, header_row=1, last_row=2, last_col=8, align="left")
    else:
        day_hours, dl_rows = build_dl_day_rows(
            bucket_index, latest_hour, dl_alerts or None
        )
        hour_labels = [h.strftime("%H:00") for h in day_hours]
        ws_dl.append(["RBS", *hour_labels])
        for _reg, _rnc, rbs, vals, _ in dl_rows:
            ws_dl.append([rbs, *vals])
        last_col = max(1 + len(hour_labels), 6)
        last_row = max(1, ws_dl.max_row)
        _format_excel_table(
            ws_dl, header_row=1, last_row=last_row, last_col=last_col, align="left"
        )

    ws_reg = wb.create_sheet("By region")
    ws_reg.append(["REG", "RNC(s)", "Sites"])
    for group in regional_groups:
        reg_alerts = list(group.get("alerts", []))
        if not reg_alerts:
            continue
        sites_text = _region_sites_lines(group, dl_only=False)
        if not sites_text:
            continue
        ws_reg.append(
            [
                str(group.get("reg", "")),
                ", ".join(group.get("rncs", [])),
                sites_text,
            ]
        )
    reg_last_row = max(1, ws_reg.max_row)
    _format_excel_table(
        ws_reg, header_row=1, last_row=reg_last_row, last_col=3, align="left"
    )

    buffer = io.BytesIO()
    wb.save(buffer)
    filename = f"IUB_DL_{latest_hour:%Y%m%d_%H00}.xlsx"
    return filename, buffer.getvalue()


@dataclass
class ReportSnapshot:
    generated_at: dt.datetime
    latest_hour: dt.datetime
    week_ago_hour: dt.datetime
    clock_target_hour: dt.datetime | None
    comparison_note: str
    recent_hours: List[dt.datetime]
    status_label: str
    status_desc: str
    band_counts: Tuple[int, int, int]
    report_alerts: List[Dict[str, object]]
    display_alerts: List[Dict[str, object]]
    regional_groups: List[Dict[str, object]]
    display_groups: List[Dict[str, object]]
    html_body: str
    plain_body: str
    report_filename: str
    report_bytes: bytes
    to_list: List[str]
    cc_list: List[str]


def build_report_snapshot(cursor: pyodbc.Cursor) -> ReportSnapshot:
    rows = fetch_iub_hourly_rows(cursor, LOOKBACK_DAYS)
    min_date, max_date = fetch_table_date_span(cursor)

    current_hour = dt.datetime.now().replace(minute=0, second=0, microsecond=0)
    latest_target_hour = current_hour - dt.timedelta(hours=DATA_LAG_HOURS)

    ctx = build_hour_maps(
        rows,
        latest_target_hour,
        cursor=cursor,
    )
    latest_hour = ctx.latest_hour
    week_ago_hour = ctx.week_ago_hour
    latest_map = ctx.latest_map
    week_ago_map = ctx.week_ago_map
    comparison_note = ctx.comparison_note
    bucket_index = ctx.bucket_index
    recent_hours = ctx.recent_hours
    clock_target_hour = ctx.clock_target_hour
    print(comparison_note)
    print(
        f"Latest DB hour: {latest_hour:%Y-%m-%d %H}:00 | "
        f"TX window: {[h.strftime('%H:00') for h in recent_hours]}"
    )
    span = warehouse_span_days(min_date, max_date)
    print(f"IUB_HRLY DATE_ID span: {min_date} .. {max_date} ({span} day(s) loaded)")
    if span is not None and span < MIN_DAYS_FOR_WEEKLY_BASELINE:
        print(
            "Note: Less than 7 days in IUB_HRLY — using intraday baseline until "
            "history is backfilled; weekly D-7 compare will apply automatically."
        )
    print(f"Rows loaded from {IUB_TABLE}: {len(rows)} hourly aggregates")

    all_alerts = find_increases(latest_map, week_ago_map)
    report_alerts, regional_groups = prepare_report_alerts(all_alerts)
    display_alerts = filter_display_alerts(report_alerts)
    display_groups = build_regional_groups(display_alerts)
    band_counts = count_last_hour_sites_by_band(report_alerts)
    report_filename, report_bytes = build_excel_attachment(
        latest_hour,
        week_ago_hour,
        comparison_note,
        display_alerts,
        display_groups,
        band_counts=band_counts,
        bucket_index=bucket_index,
        recent_hours=recent_hours,
    )

    if TEST_MAIL:
        db_test = fetch_db_recipients(cursor, TEST_GROUP_NAMES)
        to_list = normalize_email_list([*db_test, *TEST_TO_EMAILS])
        cc_list: List[str] = []
        print(
            f"TEST_MAIL=True — {len(to_list)} test recipient(s) "
            f"(DB groups {TEST_GROUP_NAMES}: {len(db_test)}, "
            f"hard-coded test: {len(TEST_TO_EMAILS)})"
        )
    else:
        db_recipients = fetch_db_recipients(cursor)
        to_list = normalize_email_list([*TO_EMAILS, *db_recipients])
        cc_list = normalize_email_list(CC_EMAILS)
        print(
            f"Recipients: {len(to_list)} "
            f"(hard-coded {len(TO_EMAILS)}, db {len(db_recipients)} from {GROUP_NAMES})"
        )
    if not to_list:
        raise RuntimeError("No recipients found. Check TO_EMAILS/DB recipients config.")

    status_label, _, _, status_desc = derive_overall_status(report_alerts, regional_groups)
    plain_body = format_alert_body(
        latest_hour,
        week_ago_hour,
        report_alerts,
        regional_groups,
        comparison_note,
        all_alerts=all_alerts,
        recent_hours=recent_hours,
    )

    html_kwargs = dict(
        bucket_index=bucket_index,
        recent_hours=recent_hours,
        clock_target_hour=clock_target_hour,
    )
    html_common = dict(
        band_counts=band_counts,
        **html_kwargs,
    )
    if status_label == "HEALTHY":
        html_body = build_status_html(
            latest_hour,
            week_ago_hour,
            comparison_note,
            report_alerts,
            [],
            **html_common,
        )
    else:
        html_body = build_status_html(
            latest_hour,
            week_ago_hour,
            comparison_note,
            display_alerts,
            display_groups,
            **html_common,
        )

    return ReportSnapshot(
        generated_at=dt.datetime.now(),
        latest_hour=latest_hour,
        week_ago_hour=week_ago_hour,
        clock_target_hour=clock_target_hour,
        comparison_note=comparison_note,
        recent_hours=list(recent_hours),
        status_label=status_label,
        status_desc=status_desc,
        band_counts=band_counts,
        report_alerts=list(report_alerts),
        display_alerts=list(display_alerts),
        regional_groups=list(regional_groups),
        display_groups=list(display_groups),
        html_body=html_body,
        plain_body=plain_body,
        report_filename=report_filename,
        report_bytes=report_bytes,
        to_list=to_list,
        cc_list=cc_list,
    )


def send_email(
    to_list: Sequence[str],
    cc_list: Sequence[str],
    subject: str,
    body: str,
    html_body: str = "",
    attachments: Sequence[Tuple[str, bytes, str]] = (),
) -> Dict[str, object]:
    if not SMTP_USER or not SMTP_PASS:
        raise RuntimeError("Set SMTP_USER and SMTP_PASS (or config.example.env).")

    msg = EmailMessage()
    message_id = f"<{uuid.uuid4()}@huawei-iub-monitor.local>"
    msg["Message-ID"] = message_id
    msg["From"] = f"{FROM_NAME} <{FROM_EMAIL}>"
    msg["To"] = ", ".join(to_list)
    if cc_list:
        msg["Cc"] = ", ".join(cc_list)
    msg["Subject"] = subject
    msg.set_content(body)
    if html_body:
        msg.add_alternative(html_body, subtype="html")
    for filename, content, mime_type in attachments:
        maintype, subtype = mime_type.split("/", 1)
        msg.add_attachment(
            content,
            maintype=maintype,
            subtype=subtype,
            filename=filename,
        )

    refused: Dict[str, object] = {}
    with smtplib.SMTP(SMTP_HOST, SMTP_PORT, timeout=60) as server:
        if SMTP_DEBUG:
            server.set_debuglevel(1)
        server.ehlo()
        server.starttls()
        server.ehlo()
        server.login(SMTP_USER, SMTP_PASS)
        refused = server.send_message(msg) or {}

    accepted = [*to_list, *cc_list]
    refused_set = {str(k).lower() for k in refused.keys()}
    accepted_final = [r for r in accepted if r.lower() not in refused_set]
    return {
        "message_id": message_id,
        "accepted": accepted_final,
        "refused": refused,
    }


def execute_report(
    *,
    send_mail: bool = True,
    write_html_path: str | None = None,
    preview_mail: bool = False,
) -> int:
    try:
        with pyodbc.connect(DEFAULT_SQL_CONN) as conn:
            cursor = conn.cursor()
            snapshot = build_report_snapshot(cursor)

            if write_html_path:
                out = os.path.abspath(write_html_path)
                with open(out, "w", encoding="utf-8") as fh:
                    fh.write(snapshot.html_body)
                print(f"HTML preview saved: {out}")
                print("Open in Chrome/Edge and toggle light/dark (browser or OS theme).")

            if not send_mail:
                return 0

            attachments = [
                (
                    snapshot.report_filename,
                    snapshot.report_bytes,
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
            ]

            if preview_mail:
                subject = (
                    f"[PREVIEW] IUB HTML — light/dark template — "
                    f"{snapshot.latest_hour:%Y-%m-%d %H}:00"
                )
                mail_attachments: Sequence[Tuple[str, bytes, str]] = ()
            elif TEST_MAIL:
                subject = (
                    f"[TEST] IUB — {snapshot.status_label} — {len(snapshot.report_alerts)} sites — "
                    f"{snapshot.latest_hour:%Y-%m-%d %H}:00"
                )
                mail_attachments = attachments
            elif snapshot.status_label == "HEALTHY":
                if not SEND_HEALTHY_STATUS_EMAIL:
                    print("Healthy — email disabled (SEND_HEALTHY_STATUS_EMAIL=False).")
                    return 0
                subject = f"[OK] IUB critical check — {snapshot.latest_hour:%Y-%m-%d %H}:00"
                mail_attachments = attachments
            elif snapshot.status_label == "IMPACTED":
                subject = (
                    f"[ALERT] IUB dashboard — {len(snapshot.report_alerts)} sites — "
                    f"{snapshot.latest_hour:%Y-%m-%d %H}:00"
                )
                mail_attachments = attachments
            else:
                subject = (
                    f"[WARN] IUB dashboard — {len(snapshot.report_alerts)} sites "
                    f"Δ≥{REPORT_MIN_DELTA_PCT:.0f}% — "
                    f"{snapshot.latest_hour:%Y-%m-%d %H}:00"
                )
                mail_attachments = attachments

            if not SMTP_USER:
                print(snapshot.plain_body)
                print(f"\nHTML length: {len(snapshot.html_body)} chars (email not sent — no SMTP_USER)")
                return 0

            send_result = send_email(
                snapshot.to_list,
                snapshot.cc_list,
                subject,
                snapshot.plain_body,
                snapshot.html_body,
                attachments=mail_attachments,
            )
            minor_n, major_n, critical_n = snapshot.band_counts
            total_n = minor_n + major_n + critical_n
            print(
                f"Email sent. status={snapshot.status_label}, "
                f"total_sites={total_n}, "
                f"listed={len(snapshot.display_alerts)} signals "
                f"(Major/Critical, Δ≥{DISPLAY_LIST_MIN_PCT:.0f}%), "
                f"regions={len(snapshot.display_groups)}, "
                f"bands: minor={minor_n}, major={major_n}, critical={critical_n}, "
                f"message_id={send_result['message_id']}, "
                f"accepted={len(send_result['accepted'])}"
            )
            if preview_mail:
                print(
                    "Preview mail sent — open in Outlook/Gmail and switch light/dark mode "
                    "to verify readability."
                )
            if send_result["refused"]:
                print(f"Refused: {send_result['refused']}")
            return 0

    except Exception as exc:
        print(f"IUB report failed: {exc}")
        return 1


def main() -> int:
    return execute_report(send_mail=True)


def print_usage() -> None:
    print(
        "Usage:\n"
        "  python app.py                 Send live alert email + Excel\n"
        "  python app.py --preview-html  Save iub_preview.html (browser light/dark check)\n"
        "  python app.py --preview-mail  Email HTML preview to TO_EMAILS (no Excel)\n"
    )


if __name__ == "__main__":
    args = sys.argv[1:]
    if not args:
        sys.exit(main())
    if args[0] in ("-h", "--help"):
        print_usage()
        sys.exit(0)
    if args[0] == "--preview-html":
        sys.exit(
            execute_report(
                send_mail=False,
                write_html_path=os.path.join(os.path.dirname(__file__) or ".", "iub_preview.html"),
            )
        )
    if args[0] == "--preview-mail":
        sys.exit(execute_report(send_mail=True, preview_mail=True))
    print_usage()
    sys.exit(2)
