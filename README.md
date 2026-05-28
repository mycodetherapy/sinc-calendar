# sinc-calendar

Console app to sync Yandex Calendar export into an Excel time tracking sheet.

## Install

```bash
python3 -m venv .venv
source .venv/bin/activate
python3 -m pip install -U pip
python3 -m pip install -r requirements.txt
```

## Run

```bash
python3 -m sinc_calendar_sync "<CALENDAR_URL>" "/path/to/FPA_Time_Tracking_2026.xlsx"
```

Optional parameters:

```bash
python3 -m sinc_calendar_sync "<CALENDAR_URL>" "/path/to/FPA_Time_Tracking_2026.xlsx" \
  --sheet "Time Tracking" \
  --fio "Даша Мысина"
```

The script upserts rows without adding new columns by matching existing rows with:
`Дата` + `ФИО` + `Описание задачи` + `Запланированное кол-во минут`.

## Build Windows .exe

### Option A: build on a Windows machine

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
.\scripts\build_windows.ps1
```

Result: `dist\sinc-calendar-sync.exe`

### Option B: GitHub Actions (recommended)

Run workflow `build-windows` (manual trigger). Download artifact `sinc-calendar-sync-windows`.

