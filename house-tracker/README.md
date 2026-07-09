# House Activity Tracker

Track house chores across **six rooms**, **toilet cleaning**, and **electricity payments** — designed for **iPhone Safari**.

## Features

| Area | What it tracks |
|------|----------------|
| **6 rooms** | Living Room, Kitchen, 3 Bedrooms, Store/Hall |
| **Room activities** | General clean, sweep & mop, organize, deep clean, laundry |
| **Toilet** | Last cleaned, who cleaned, next due (default every 3 days) |
| **Electricity** | Amount paid, kWh, who paid, next due (default every 30 days) |

Status colors: **green** = up to date, **amber** = due soon, **red** = overdue.

## Quick start (Windows / Mac / Linux)

```bash
cd house-tracker
pip install -r requirements.txt
copy config.example.env .env   # Windows
# cp config.example.env .env   # Mac/Linux
# Edit .env — set HOUSE_ACCESS_TOKEN
python app.py
```

Or on Windows:

```powershell
cd house-tracker
copy config.example.env .env
.\run.ps1
```

## Open on iPhone

1. Run the app on a PC on your home Wi‑Fi (note the PC IP address)
2. In Safari open:
   ```
   http://<pc-ip>:5050/?token=YOUR_TOKEN
   ```
3. **Share → Add to Home Screen** for an app-like icon

## Daily use

1. **Home** — see all 6 rooms and what needs attention
2. Tap a **room** → log who cleaned and what they did
3. **Toilet** tab → log toilet cleaning
4. **Power** tab → log electricity payment (amount in TZS)

## Settings (.env)

| Variable | Default | Meaning |
|----------|---------|---------|
| `HOUSE_ACCESS_TOKEN` | *(required)* | Login token for phone/browser |
| `TOILET_INTERVAL_DAYS` | `3` | Days between toilet cleanings |
| `ELECTRICITY_INTERVAL_DAYS` | `30` | Days between electricity payments |
| `ROOM_STALE_DAYS` | `7` | Days before a room shows as overdue |
| `WEB_PORT` | `5050` | Server port |

## Data

All records are stored in SQLite at `house-tracker/data/house.db`. Back up this file to keep your history.

## API

| Endpoint | Method | Purpose |
|----------|--------|---------|
| `/api/dashboard` | GET | Full dashboard JSON |
| `/api/rooms/:id/activities` | POST | Log room activity |
| `/api/toilet/cleanings` | POST | Log toilet cleaning |
| `/api/electricity/payments` | POST | Log electricity payment |
