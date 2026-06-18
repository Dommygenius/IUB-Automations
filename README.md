# IUB hourly health report



Automated email for **Iub Rejection (DL)** and **Frames Too Late** from `[GSM_KPI].[dbo].[IUB_HRLY]`.



## Production (TIGO server)



**Folder:** `E:\Projects Running\IUB`



### 1. Deploy from dev PC



```powershell

cd D:\Projects\IUB

.\GO_PRODUCTION.ps1

```



### 2. On server — one-time setup



```powershell

cd "E:\Projects Running\IUB"

copy config.example.env .env

# Edit .env — set SQL_CONN and SMTP_PASS

pip install -r requirements.txt

```



### 3. Test one live run



```powershell

.\run_production.ps1

```



Check `logs\iub_*.log` and inbox. Console should show `Recipients: N (hard-coded 10, db …)`.



### 4. Schedule hourly (Administrator)



```powershell

.\install_hourly_task.ps1

```



Runs every hour at **:10** (adjust after KPI load). Task name: **IUB Hourly Health Report**.



### Recipients



- Hard-coded list in `app.py` (`TO_EMAILS`)

- Plus DB groups: **TX**, **IP**, **PE_TX**, **FME** from `[CONFIG_DATA].[dbo].[users]`

- Disable DB: `$env:USE_DB_RECIPIENTS = "false"`



## Dev / test



```powershell

python app.py                      # live email + Excel

python app.py --preview-html       # save iub_preview.html

python app.py --preview-mail       # preview email (no Excel attachment)

```



## Key settings



| Setting | Default | Meaning |

|--------|---------|---------|

| `DATA_LAG_HOURS` | `2` | D hour = newest hour in DB (~2h behind clock) |

| `RECENT_HOURS_WINDOW` | `3` | 3 hour columns in email (e.g. 07, 08, 09) |

| `REPORT_MIN_DELTA_PCT` | `5` | Site appears if last-hour Δ % ≥ 5% |

| `USE_DB_RECIPIENTS` | `true` | Merge TX/IP/PE_TX/FME from DB |



## Build tag



`IUB_BUILD` in `app.py` — verified by `GO_PRODUCTION.ps1`.


