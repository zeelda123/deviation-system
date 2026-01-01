# Avvikelsesystem (kundredo demo) – med länk via deployment

## What it does
Upload a CSV timesheet and get:
- dashboard of analysis runs
- deviation flags (overlaps, long shifts, short breaks, duplicates)
- summary counts

## Run locally
```bash
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
uvicorn app.main:app --reload --host 0.0.0.0 --port 8000
```
Open: http://localhost:8000

## Add a simple access token (optional)
Set env var:
- DEMO_TOKEN=your_secret
Then access with `?token=your_secret` in the URL or set header `X-Demo-Token`.

## Deploy to Render (gives you a link)
1. Push this folder to a GitHub repo.
2. Create a new **Web Service** on Render:
   - Runtime: Docker (or Python)
   - Build: `pip install -r requirements.txt` (if Python runtime)
   - Start: `uvicorn app.main:app --host 0.0.0.0 --port $PORT`
3. Add env vars if you want:
   - DEMO_TOKEN=your_secret
   - DATABASE_URL=sqlite:///./deviations.db (default) or use Render Postgres
4. Deploy → Render gives you a public URL (your link).

## CSV format
Required columns:
employee_id, employee_name, date (YYYY-MM-DD), start_time (HH:MM), end_time (HH:MM), break_minutes, location

Download sample CSV at:
`/api/sample.csv`


## AiAi import (simple)
- Upload CSV/XLSX
- Click 'Förhandsgranska & matcha kolumner'
- Adjust mapping (or save as 'AiAi-mall')
- Analyze → you get a shareable run link

## Supported files
- .csv
- .xlsx/.xls (via openpyxl)
