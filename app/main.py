import os
import io
import csv
import uuid
import json
from datetime import datetime, timedelta
from typing import List, Optional, Dict, Any, Tuple

import pandas as pd
from fastapi import FastAPI, Request, UploadFile, File, Form, Depends, HTTPException
from fastapi.responses import HTMLResponse, RedirectResponse, JSONResponse, Response
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from sqlalchemy import create_engine, Column, Integer, String, DateTime, Text
from sqlalchemy.orm import sessionmaker, declarative_base, Session

APP_NAME = "Avvikelsesystem"
DB_URL = os.getenv("DATABASE_URL", "sqlite:///./deviations.db")
# Normalize sqlite URL for SQLAlchemy when running in Render (DATABASE_URL may be postgres there)
if DB_URL.startswith("sqlite:///"):
    connect_args = {"check_same_thread": False}
else:
    connect_args = {}

engine = create_engine(DB_URL, connect_args=connect_args)
SessionLocal = sessionmaker(autocommit=False, autoflush=False, bind=engine)
Base = declarative_base()

# Simple shared secret token for demo (replace with real auth in prod)
DEMO_TOKEN = os.getenv("DEMO_TOKEN", "").strip()

class Run(Base):
    __tablename__ = "runs"
    id = Column(Integer, primary_key=True, index=True)
    run_id = Column(String(64), unique=True, index=True, nullable=False)
    created_at = Column(DateTime, default=datetime.utcnow, nullable=False)
    title = Column(String(200), default="Analys", nullable=False)
    meta_json = Column(Text, default="{}", nullable=False)
    report_json = Column(Text, default="{}", nullable=False)

Base.metadata.create_all(bind=engine)

def get_db():
    db = SessionLocal()
    try:
        yield db
    finally:
        db.close()

def require_token(request: Request):
    if not DEMO_TOKEN:
        return
    token = request.headers.get("X-Demo-Token") or request.query_params.get("token")
    if token != DEMO_TOKEN:
        raise HTTPException(status_code=401, detail="Unauthorized (missing/invalid token)")

templates = Jinja2Templates(directory=str((Path(__file__).parent / "templates").resolve()))

app = FastAPI(title=APP_NAME, version="0.2.0")
app.mount("/static", StaticFiles(directory=str((Path(__file__).parent / "static").resolve())), name="static")

EXPECTED_COLUMNS = [
    "employee_id", "employee_name", "date", "start_time", "end_time", "break_minutes", "location"
]


def read_table_from_upload(content: bytes, filename: str) -> pd.DataFrame:
    name = (filename or "").lower()
    if name.endswith(".xlsx") or name.endswith(".xls"):
        return pd.read_excel(io.BytesIO(content), engine="openpyxl")
    # default: csv
    return pd.read_csv(io.BytesIO(content))

def guess_mapping(columns: List[str]) -> Dict[str, str]:
    """
    Best-effort mapping for messy exports (including AiAi-like Swedish headers).
    Returns dict of required_field -> source_column (or "" if unknown).
    """
    cols = [c.strip() for c in columns]
    lcols = [c.strip().lower() for c in columns]
    def find_any(patterns: List[str]) -> str:
        for p in patterns:
            for c, lc in zip(cols, lcols):
                if p in lc:
                    return c
        return ""
    return {
        "employee_id": find_any(["employee_id","anställd_id","anstalld_id","personnummer","pnr","id"]),
        "employee_name": find_any(["employee_name","anställd","anstalld","namn","name","personal"]),
        "date": find_any(["date","datum","dag"]),
        "start_time": find_any(["start_time","starttid","start tid","start"]),
        "end_time": find_any(["end_time","sluttid","slut tid","slut","end"]),
        "break_minutes": find_any(["break_minutes","rast","rastmin","rast minuter","pause","break"]),
        "location": find_any(["location","plats","enhet","kund","address","adress"]),
    }

def parse_timesheet(df: pd.DataFrame) -> pd.DataFrame:
    # Accept a few common variants
    rename_map = {}
    for c in df.columns:
        lc = c.strip().lower()
        if lc in ["employee", "employeeid", "anställd_id", "anstalld_id"]:
            rename_map[c] = "employee_id"
        elif lc in ["name", "employee_name", "anställd", "anstalld_namn"]:
            rename_map[c] = "employee_name"
        elif lc in ["datum", "date"]:
            rename_map[c] = "date"
        elif lc in ["start", "starttid", "start_time"]:
            rename_map[c] = "start_time"
        elif lc in ["end", "sluttid", "end_time"]:
            rename_map[c] = "end_time"
        elif lc in ["break", "rast", "break_minutes", "rast_minuter"]:
            rename_map[c] = "break_minutes"
        elif lc in ["location", "plats", "enhet"]:
            rename_map[c] = "location"
    df = df.rename(columns=rename_map)

    missing = [c for c in EXPECTED_COLUMNS if c not in df.columns]
    if missing:
        raise ValueError(f"Saknade kolumner: {', '.join(missing)}")

    # Coerce
    df["date"] = pd.to_datetime(df["date"], errors="coerce").dt.date
    if df["date"].isna().any():
        raise ValueError("Kunde inte tolka vissa datum i kolumnen 'date'/'datum'.")

    def to_time(s):
        if pd.isna(s):
            return None
        s = str(s).strip()
        # allow HH:MM or HH.MM
        s = s.replace(".", ":")
        try:
            return datetime.strptime(s, "%H:%M").time()
        except Exception:
            return None

    df["start_time"] = df["start_time"].apply(to_time)
    df["end_time"] = df["end_time"].apply(to_time)
    if df["start_time"].isna().any() or df["end_time"].isna().any():
        raise ValueError("Kunde inte tolka vissa tider. Använd format HH:MM.")

    df["break_minutes"] = pd.to_numeric(df["break_minutes"], errors="coerce").fillna(0).astype(int)
    df["employee_id"] = df["employee_id"].astype(str)
    df["employee_name"] = df["employee_name"].astype(str)
    df["location"] = df["location"].astype(str)

    return df

def minutes_between(start_t, end_t) -> int:
    # Handles overnight shifts (end < start)
    d0 = datetime(2000, 1, 1, start_t.hour, start_t.minute)
    d1 = datetime(2000, 1, 1, end_t.hour, end_t.minute)
    if d1 < d0:
        d1 += timedelta(days=1)
    return int((d1 - d0).total_seconds() // 60)

def build_flags(df: pd.DataFrame) -> List[Dict[str, Any]]:
    flags = []

    # 1) Too long shift
    for _, r in df.iterrows():
        dur = minutes_between(r["start_time"], r["end_time"]) - int(r["break_minutes"])
        if dur > 12*60:
            flags.append({
                "type": "LONG_SHIFT",
                "severity": "high",
                "employee_id": r["employee_id"],
                "employee_name": r["employee_name"],
                "date": str(r["date"]),
                "location": r["location"],
                "message": f"Arbetstid {dur/60:.1f} h (inkl. rast avdragen) över 12h.",
            })

    # 2) Missing break for long work
    for _, r in df.iterrows():
        raw = minutes_between(r["start_time"], r["end_time"])
        if raw >= 6*60 and int(r["break_minutes"]) < 30:
            flags.append({
                "type": "BREAK_TOO_SHORT",
                "severity": "medium",
                "employee_id": r["employee_id"],
                "employee_name": r["employee_name"],
                "date": str(r["date"]),
                "location": r["location"],
                "message": f"Pass {raw/60:.1f} h men rast {int(r['break_minutes'])} min (<30).",
            })

    # 3) Overlaps per employee per day
    df2 = df.copy()
    df2["start_min"] = df2.apply(lambda x: minutes_between(datetime.strptime("00:00","%H:%M").time(), x["start_time"]), axis=1)
    df2["end_min"] = df2.apply(lambda x: minutes_between(datetime.strptime("00:00","%H:%M").time(), x["end_time"]), axis=1)
    # adjust overnight: if end_min < start_min, add 1440
    df2.loc[df2["end_min"] < df2["start_min"], "end_min"] += 1440

    for (eid, d), g in df2.groupby(["employee_id","date"]):
        g = g.sort_values("start_min")
        prev_end = None
        prev_row = None
        for _, row in g.iterrows():
            if prev_end is not None and row["start_min"] < prev_end:
                flags.append({
                    "type": "OVERLAP",
                    "severity": "high",
                    "employee_id": eid,
                    "employee_name": row["employee_name"],
                    "date": str(d),
                    "location": row["location"],
                    "message": f"Överlappande pass för samma anställd (start {row['start_time']} innan föregående slut).",
                })
                break
            prev_end = row["end_min"]
            prev_row = row

    # 4) Duplicate identical rows
    dup_cols = ["employee_id","date","start_time","end_time","location"]
    dups = df.duplicated(subset=dup_cols, keep=False)
    for _, r in df[dups].iterrows():
        flags.append({
            "type": "DUPLICATE_ROW",
            "severity": "low",
            "employee_id": r["employee_id"],
            "employee_name": r["employee_name"],
            "date": str(r["date"]),
            "location": r["location"],
            "message": "Dubbelregistrering (identiskt pass).",
        })

    return flags

def summary(flags: List[Dict[str, Any]]) -> Dict[str, Any]:
    by_type = {}
    by_sev = {"low":0,"medium":0,"high":0}
    for f in flags:
        by_type[f["type"]] = by_type.get(f["type"], 0) + 1
        by_sev[f["severity"]] = by_sev.get(f["severity"], 0) + 1
    return {"total": len(flags), "by_type": by_type, "by_severity": by_sev}

@app.get("/", response_class=HTMLResponse)
def home(request: Request):
    return templates.TemplateResponse("home.html", {"request": request, "app_name": APP_NAME})

@app.get("/runs", response_class=HTMLResponse)
def runs(request: Request, db: Session = Depends(get_db)):
    require_token(request)
    items = db.query(Run).order_by(Run.created_at.desc()).limit(30).all()
    view_items = []
    for it in items:
        try:
            meta = json.loads(it.meta_json)
        except Exception:
            meta = {}
        view_items.append({"run_id": it.run_id, "created_at": it.created_at, "title": it.title, "meta": meta})
    return templates.TemplateResponse("runs.html", {"request": request, "items": view_items, "app_name": APP_NAME, "token": request.query_params.get("token","")})

@app.get("/runs/{run_id}", response_class=HTMLResponse)
def run_detail(run_id: str, request: Request, db: Session = Depends(get_db)):
    require_token(request)
    item = db.query(Run).filter(Run.run_id==run_id).first()
    if not item:
        raise HTTPException(404, "Not found")
    report = json.loads(item.report_json)
    meta = json.loads(item.meta_json)
    return templates.TemplateResponse("run_detail.html", {
        "request": request, "item": item, "report": report, "meta": meta, "app_name": APP_NAME, "token": request.query_params.get("token","")
    })

@app.post("/api/analyze")
async def api_analyze(
    request: Request,
    title: str = Form("Analys"),
    file: UploadFile = File(...),
    db: Session = Depends(get_db)
):
    require_token(request)
    if not file.filename.lower().endswith(".csv"):
        raise HTTPException(400, "Please upload a CSV file.")

    content = await file.read()
    try:
        df = pd.read_csv(io.BytesIO(content))
        df = parse_timesheet(df)
        flags = build_flags(df)
        rep = {"summary": summary(flags), "flags": flags}
        run_id = uuid.uuid4().hex[:12]
        meta = {
            "title": title,
            "filename": file.filename,
            "rows": int(df.shape[0]),
            "created_at": datetime.utcnow().isoformat() + "Z",
            "columns": list(df.columns),
        }
        item = Run(run_id=run_id, title=title, meta_json=json.dumps(meta), report_json=json.dumps(rep))
        db.add(item)
        db.commit()
        return {"ok": True, "run_id": run_id}
    except ValueError as e:
        raise HTTPException(400, str(e))
    except Exception as e:
        raise HTTPException(500, f"Failed to analyze: {e}")

@app.get("/api/runs/{run_id}")
def api_get_run(run_id: str, request: Request, db: Session = Depends(get_db)):
    require_token(request)
    item = db.query(Run).filter(Run.run_id==run_id).first()
    if not item:
        raise HTTPException(404, "Not found")
    return {"run_id": item.run_id, "created_at": item.created_at.isoformat()+"Z", "title": item.title,
            "meta": json.loads(item.meta_json), "report": json.loads(item.report_json)}


@app.post("/api/preview")
async def api_preview(request: Request, file: UploadFile = File(...)):
    """
    Upload CSV/XLSX and get columns + sample rows + a best-effort mapping suggestion.
    """
    require_token(request)
    content = await file.read()
    try:
        df = read_table_from_upload(content, file.filename)
        # keep first 10 rows for preview (as strings)
        preview = df.head(10).fillna("").astype(str).to_dict(orient="records")
        cols = [str(c) for c in df.columns.tolist()]
        return {"ok": True, "columns": cols, "preview_rows": preview, "suggested_mapping": guess_mapping(cols)}
    except Exception as e:
        raise HTTPException(400, f"Could not read file: {e}")

@app.post("/api/analyze_mapped")
async def api_analyze_mapped(
    request: Request,
    title: str = Form("Analys"),
    mapping_json: str = Form(...),
    file: UploadFile = File(...),
    db: Session = Depends(get_db)
):
    """
    Analyze using a user-provided column mapping (supports AiAi exports).
    mapping_json should be a JSON dict: required_field -> source_column
    """
    require_token(request)
    content = await file.read()
    try:
        mapping = json.loads(mapping_json)
        df0 = read_table_from_upload(content, file.filename)
        # build normalized DF with expected columns
        norm = pd.DataFrame()
        for req_col in EXPECTED_COLUMNS:
            src_col = mapping.get(req_col, "")
            if not src_col:
                raise ValueError(f"Mapping saknar fältet: {req_col}")
            if src_col not in df0.columns:
                raise ValueError(f"Kolumnen '{src_col}' finns inte i filen.")
            norm[req_col] = df0[src_col]

        df = parse_timesheet(norm)
        flags = build_flags(df)
        rep = {"summary": summary(flags), "flags": flags}
        run_id = uuid.uuid4().hex[:12]
        meta = {
            "title": title,
            "filename": file.filename,
            "rows": int(df.shape[0]),
            "created_at": datetime.utcnow().isoformat() + "Z",
            "columns": list(df.columns),
            "mapping": mapping,
        }
        item = Run(run_id=run_id, title=title, meta_json=json.dumps(meta), report_json=json.dumps(rep))
        db.add(item)
        db.commit()
        return {"ok": True, "run_id": run_id}
    except ValueError as e:
        raise HTTPException(400, str(e))
    except Exception as e:
        raise HTTPException(500, f"Failed to analyze: {e}")

@app.get("/api/runs/{run_id}/export_flags.csv")
def export_flags_csv(run_id: str, request: Request, db: Session = Depends(get_db)):
    """
    Export flags for a run as CSV for easy sharing.
    """
    require_token(request)
    item = db.query(Run).filter(Run.run_id==run_id).first()
    if not item:
        raise HTTPException(404, "Not found")
    rep = json.loads(item.report_json)
    flags = rep.get("flags", [])
    out = io.StringIO()
    w = csv.writer(out)
    w.writerow(["severity","type","employee_id","employee_name","date","location","message"])
    for f in flags:
        w.writerow([f.get("severity",""), f.get("type",""), f.get("employee_id",""), f.get("employee_name",""),
                    f.get("date",""), f.get("location",""), f.get("message","")])
    return Response(content=out.getvalue(), media_type="text/csv",
                    headers={"Content-Disposition": f"attachment; filename=flags_{run_id}.csv"})
@app.get("/api/sample.csv")
def sample_csv():
    # provide a sample dataset
    sample = io.StringIO()
    w = csv.writer(sample)
    w.writerow(["employee_id","employee_name","date","start_time","end_time","break_minutes","location"])
    w.writerow(["101","Ali","2026-01-01","07:00","15:30","30","Enhet A"])
    w.writerow(["102","Sara","2026-01-01","08:00","20:30","15","Enhet A"])  # long + short break
    w.writerow(["101","Ali","2026-01-01","14:00","18:00","0","Enhet A"])   # overlap
    w.writerow(["103","Klas","2026-01-01","22:00","06:30","30","Enhet B"]) # overnight
    w.writerow(["103","Klas","2026-01-01","22:00","06:30","30","Enhet B"]) # duplicate
    return Response(content=sample.getvalue(), media_type="text/csv", headers={"Content-Disposition":"attachment; filename=sample_timesheet.csv"})
