# IUB hourly health report

Automated email for **Iub Rejection (DL)** and **Frames Too Late** from `[GSM_KPI].[dbo].[IUB_HRLY]`.

## Production (TIGO server)

**Folder:** `E:\Projects Running\IUB`

### 1. Deploy from dev PC

```powershell
cd "D:\Projects Running\IUB_TEST"
.\GO_PRODUCTION.ps1
```

### 2. On server — one-time setup

```powershell
cd "E:\Projects Running\IUB"
copy config.example.env .env
# Edit .env — set SQL_CONN and SMTP_PASS; keep TEST_MAIL=false
pip install -r requirements.txt
```

### 3. Test one live production run

```powershell
.\run_production.ps1
```

Check `logs\iub_*.log` and inbox. Console should show:

`Recipients: N (hard-coded 10, db … from TX, IP, PE_TX, FME)`

**Not** `TEST_MAIL=True`.

### 4. Schedule hourly (Administrator)

```powershell
.\install_hourly_task.ps1
```

Runs every hour at **:10**. Task name: **IUB Hourly Health Report**.

## Recipients (production)

- Hard-coded `TO_EMAILS` in `app.py`
- Plus DB groups: **TX**, **IP**, **PE_TX**, **FME** from `[CONFIG_DATA].[dbo].[users]`
- Set `TEST_MAIL=true` in `.env` to send only to **NPM GURU** (test)

## Dev / test

```powershell
$env:TEST_MAIL = "true"
python app.py                      # live email + Excel to NPM GURU only
python app.py --preview-html       # save iub_preview.html
python app.py --preview-mail       # preview email (no Excel attachment)
```

## Dashboard

| Item | Setting |
|------|---------|
| D hour | Newest loaded hour in DB (`DATA_LAG_HOURS=2`) |
| TX window | Last 3 DB hours in email table |
| Baseline | D-7 same hour |
| Bands | Minor 2–4 %, Major 4–8 %, Critical ≥ 8 % |
| Listing | **Major + Critical only** (Minor counted, not listed) |
| KPI strip | Total sites, Minor, Major, Critical, Regions |

## Key settings

| Setting | Production default | Meaning |
|--------|-------------------|---------|
| `TEST_MAIL` | `false` | Production TO + DB groups |
| `DATA_LAG_HOURS` | `2` | D hour ~2h behind clock |
| `RECENT_HOURS_WINDOW` | `3` | 3 hour columns in email |
| `REPORT_MIN_DELTA_PCT` | `2` | Detect sites from 2 % (Minor band) |
| `DISPLAY_LIST_MIN_PCT` | `4` | Table/Excel list Major+Critical only |
| `USE_DB_RECIPIENTS` | `true` | Merge TX/IP/PE_TX/FME from DB |

## Build tag

`IUB_BUILD` in `app.py` — verified by `GO_PRODUCTION.ps1` (`20260618-iub-prod`).
