import os
import shutil
import time
from pathlib import Path
from typing import Optional

from fastapi import FastAPI, UploadFile, File, Query, HTTPException, Form, BackgroundTasks
from fastapi.responses import HTMLResponse, FileResponse, JSONResponse
from starlette.requests import Request
from pydantic import BaseModel

from contextlib import asynccontextmanager

import config
import database
import scanner
import scheduler
import excel_manager
import google_sheets
import dummy_data

BASE_DIR = Path(__file__).resolve().parent

@asynccontextmanager
async def lifespan(app: FastAPI):
    # 1. Initialize SQLite Database
    database.init_db()

    # Load persistent settings
    db_sheet_url = database.get_setting("google_sheet_url")
    if db_sheet_url:
        config.GOOGLE_SHEET_ID_OR_URL = db_sheet_url
    db_sheet_enabled = database.get_setting("google_sheets_enabled")
    if db_sheet_enabled:
        config.GOOGLE_SHEETS_ENABLED = db_sheet_enabled.lower() in ("true", "1", "yes")

    # 2. Seed database from local Excel master file or built-in dummy demo catalog
    summary = database.get_dashboard_summary()
    if summary["total_listings"] == 0:
        if os.path.exists(config.DEFAULT_EXCEL_PATH):
            try:
                listings = excel_manager.load_master_excel(config.DEFAULT_EXCEL_PATH)
                database.upsert_master_listings(listings)
                print(f"[STARTUP] Seeded database with {len(listings)} listings from {config.DEFAULT_EXCEL_PATH}")
            except Exception as e:
                print(f"[STARTUP] Failed to seed master excel: {e}")
        else:
            count = dummy_data.seed_dummy_listings()
            print(f"[STARTUP] No master Excel present; seeded {count} synthetic demo clothing listings.")

    # 3. Start scheduler for periodic scans and 24/7 keep-alive pings
    scheduler.start_scheduler()
    print("[STARTUP] Scheduler started successfully.")
    yield
    scheduler.stop_scheduler()
    print("[SHUTDOWN] Scheduler stopped.")

app = FastAPI(title="Amazon Clothing Mapping — Apparel Price & Size Sentinel", lifespan=lifespan)

START_TIME = time.time()

# --- Keep-Alive & Health Check Endpoints ---
@app.api_route("/ping", methods=["GET", "HEAD"])
@app.api_route("/health", methods=["GET", "HEAD"])
def health_check():
    return {
        "status": "healthy",
        "service": "amazon-clothing-mapping",
        "brand": config.BRAND_NAME,
        "uptime_seconds": round(time.time() - START_TIME, 1),
        "keep_alive": "active"
    }

# --- Dashboard Home ---
@app.api_route("/", methods=["GET", "HEAD"], response_class=HTMLResponse)
def index_page(request: Request):
    index_file = BASE_DIR / "templates" / "index.html"
    return FileResponse(str(index_file))

# --- API Endpoints ---
@app.get("/api/status")
def get_status():
    summary = database.get_dashboard_summary()
    scan_progress = scanner.get_scan_status()
    return {
        "summary": summary,
        "scan_progress": scan_progress,
        "brand_name": config.BRAND_NAME,
        "authorized_seller": config.AUTHORIZED_SELLER,
        "company_seller": config.COMPANY_SELLER,
        "scan_interval_minutes": config.SCAN_INTERVAL_MINUTES
    }

@app.get("/api/matrix")
def get_matrix():
    return database.get_style_matrix_summary()

@app.get("/api/pipeline")
def get_pipeline():
    return database.get_future_pipeline_skus()

@app.get("/api/listings")
@app.get("/api/asins")
def get_listings(
    filter_type: Optional[str] = Query(None),
    size: Optional[str] = Query(None),
    style: Optional[str] = Query(None),
    search: Optional[str] = Query(None),
    limit: int = Query(2000),
    offset: int = Query(0)
):
    return database.get_listings_list(
        filter_type=filter_type,
        size=size,
        style=style,
        search=search,
        limit=limit,
        offset=offset
    )

@app.get("/api/logs")
def get_logs(limit: int = Query(200)):
    return database.get_change_log(limit=limit)

@app.post("/api/scan")
def trigger_manual_scan():
    started = scanner.trigger_background_scan()
    if started:
        return {"status": "started", "message": "Catalog sweep initiated across all unique ASINs."}
    else:
        return {"status": "already_running", "message": "A sweep is already in progress. Please wait for it to complete."}

@app.get("/api/download-report")
def download_excel_report():
    try:
        report_path = excel_manager.generate_report_excel()
        return FileResponse(
            path=report_path,
            filename=f"clothing_monitoring_report_{time.strftime('%Y%m%d_%H%M%S')}.xlsx",
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Failed to generate report: {e}")

@app.get("/api/download-template")
def download_catalog_template():
    try:
        template_path = excel_manager.generate_catalog_template_excel()
        return FileResponse(
            path=template_path,
            filename=f"clothing_master_catalog_template_{time.strftime('%Y%m%d')}.xlsx",
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Failed to generate catalog template: {e}")

@app.post("/api/upload-excel")
async def upload_excel(
    file: UploadFile = File(...),
    sync_mode: str = Form("merge")
):
    if not file.filename.endswith((".xlsx", ".xls")):
        raise HTTPException(status_code=400, detail="Only Excel files (.xlsx, .xls) are accepted.")

    temp_path = BASE_DIR / "uploaded_master.xlsx"
    with open(temp_path, "wb") as buffer:
        shutil.copyfileobj(file.file, buffer)

    try:
        listings = excel_manager.load_master_excel(str(temp_path))
        if not listings:
            raise HTTPException(status_code=400, detail="No valid listing rows found in uploaded file.")

        stats = database.upsert_master_listings(listings, sync_mode=sync_mode)
        # Always persist the complete master catalog to disk
        excel_manager.generate_catalog_template_excel(config.DEFAULT_EXCEL_PATH)
        if temp_path.exists():
            temp_path.unlink()

        return {
            "status": "ok",
            "stats": stats,
            "message": f"Catalog updated: {stats.get('inserted', 0)} added, {stats.get('updated', 0)} updated, {stats.get('deleted', 0)} removed ({stats.get('total', len(listings))} total listings)."
        }
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Failed to parse uploaded file: {e}")

class CommentPayload(BaseModel):
    parent_sku: str
    comment: str

@app.post("/api/comment")
def save_comment(payload: CommentPayload):
    database.save_style_comment(payload.parent_sku, payload.comment)
    return {"status": "ok", "message": "Comment updated successfully."}

class SettingsPayload(BaseModel):
    authorized_seller: Optional[str] = None
    company_seller: Optional[str] = None
    scan_interval: Optional[int] = None
    concurrent_workers: Optional[int] = None
    delay_between_requests: Optional[float] = None
    callmebot_phone: Optional[str] = None
    callmebot_key: Optional[str] = None
    smtp_user: Optional[str] = None
    smtp_pass: Optional[str] = None
    alert_email: Optional[str] = None
    secondary_ping_url: Optional[str] = None
    google_sheet_url: Optional[str] = None
    google_sheets_enabled: Optional[bool] = None

@app.get("/api/settings")
def get_settings():
    return {
        "brand_name": config.BRAND_NAME,
        "authorized_seller": config.AUTHORIZED_SELLER,
        "company_seller": config.COMPANY_SELLER,
        "scan_interval": config.SCAN_INTERVAL_MINUTES,
        "concurrent_workers": config.CONCURRENT_WORKERS,
        "delay_between_requests": config.DELAY_BETWEEN_REQUESTS,
        "callmebot_phone": config.CALLMEBOT_PHONE,
        "callmebot_key": config.CALLMEBOT_API_KEY,
        "smtp_user": config.SMTP_USER,
        "alert_email": config.ALERT_RECIPIENT_EMAIL,
        "secondary_ping_url": config.SECONDARY_PING_URL,
        "google_sheet_url": config.GOOGLE_SHEET_ID_OR_URL,
        "google_sheets_enabled": config.GOOGLE_SHEETS_ENABLED,
        "service_account_email": google_sheets.get_service_account_email() or "Not configured (service_account.json missing)"
    }

@app.post("/api/settings")
def update_settings(payload: SettingsPayload):
    if payload.authorized_seller is not None and payload.authorized_seller.strip():
        config.AUTHORIZED_SELLER = payload.authorized_seller.strip()
    if payload.company_seller is not None and payload.company_seller.strip():
        config.COMPANY_SELLER = payload.company_seller.strip()
    if payload.scan_interval and payload.scan_interval >= 10:
        config.SCAN_INTERVAL_MINUTES = payload.scan_interval
    if payload.concurrent_workers and 1 <= payload.concurrent_workers <= 30:
        config.CONCURRENT_WORKERS = payload.concurrent_workers
    if payload.delay_between_requests and 0.05 <= payload.delay_between_requests <= 5.0:
        config.DELAY_BETWEEN_REQUESTS = payload.delay_between_requests
    if payload.google_sheet_url is not None:
        config.GOOGLE_SHEET_ID_OR_URL = payload.google_sheet_url.strip()
        database.set_setting("google_sheet_url", config.GOOGLE_SHEET_ID_OR_URL)
    if payload.google_sheets_enabled is not None:
        config.GOOGLE_SHEETS_ENABLED = payload.google_sheets_enabled
        database.set_setting("google_sheets_enabled", "true" if config.GOOGLE_SHEETS_ENABLED else "false")
    if payload.callmebot_phone is not None:
        config.CALLMEBOT_PHONE = payload.callmebot_phone.strip()
        config.CALLMEBOT_ENABLED = bool(config.CALLMEBOT_PHONE)
    if payload.callmebot_key is not None:
        config.CALLMEBOT_API_KEY = payload.callmebot_key.strip()
    if payload.smtp_user is not None:
        config.SMTP_USER = payload.smtp_user.strip()
        config.EMAIL_NOTIFICATIONS_ENABLED = bool(config.SMTP_USER)
    if payload.smtp_pass is not None and payload.smtp_pass.strip():
        config.SMTP_PASS = payload.smtp_pass.strip()
    if payload.alert_email is not None:
        config.ALERT_RECIPIENT_EMAIL = payload.alert_email.strip()
    if payload.secondary_ping_url is not None:
        config.SECONDARY_PING_URL = payload.secondary_ping_url.strip()

    return {"status": "ok", "message": "Settings updated successfully."}

@app.post("/api/sync-google-sheets")
def trigger_google_sheets_sync():
    import google_sheets
    result = google_sheets.sync_to_google_sheet()
    if result["success"]:
        return result
    else:
        raise HTTPException(status_code=400, detail=result["message"])

@app.post("/api/auto-heal")
def trigger_auto_healing(background_tasks: BackgroundTasks):
    import auto_fixer
    background_tasks.add_task(auto_fixer.run_auto_heal)
    return {"status": "ok", "message": "Automatic self-healing & purge started in background. Worksheets and database bounds are being verified."}

if __name__ == "__main__":
    import uvicorn
    uvicorn.run("app:app", host=config.HOST, port=config.PORT, reload=False)
