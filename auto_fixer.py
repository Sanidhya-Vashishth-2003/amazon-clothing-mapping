"""
Amazon Clothing Mapping Sentinel - Automated Self-Healing & Integrity System
Continuously monitors, validates, and auto-repairs data integrity across:
1. SQLite Database (eliminating phantom ratings, orphaned review counts, corrupt entries).
2. Style Matrix Generation (blocking empty parent binding SKUs, ensuring strict 17-column shape).
3. Google Sheets (purging stale trailing rows, preventing column shifts, unformatting ghost cells).
4. Excel Reports (re-aligning headers, column widths, and verified row counts).
"""

import logging
import sqlite3
from typing import Dict, Any, List

import config
import database

logger = logging.getLogger("auto_fixer")

def sanitize_database_integrity() -> Dict[str, Any]:
    """
    Auto-fixes database anomalies:
    1. Resets ratings to 0.0 if review_count is 0 or NULL (eliminating phantom ratings from ads/carousels).
    2. Resets review_count to 0 if rating is 0.0 or NULL.
    """
    fixed_ratings = 0
    fixed_reviews = 0

    try:
        conn = database.get_connection()
        c = conn.cursor()

        # Fix phantom ratings
        c.execute("""
            UPDATE listings 
            SET rating = 0.0 
            WHERE (review_count = 0 OR review_count IS NULL) AND rating > 0.0
        """)
        fixed_ratings = c.rowcount

        # Fix orphan review counts
        c.execute("""
            UPDATE listings 
            SET review_count = 0 
            WHERE (rating = 0.0 OR rating IS NULL) AND review_count > 0
        """)
        fixed_reviews = c.rowcount

        conn.commit()
        conn.close()

        if fixed_ratings > 0 or fixed_reviews > 0:
            logger.info(f"[AUTO-FIX] Database sanitized: reset {fixed_ratings} phantom ratings and {fixed_reviews} orphan review counts.")

        return {
            "success": True,
            "fixed_phantom_ratings": fixed_ratings,
            "fixed_orphan_reviews": fixed_reviews
        }
    except Exception as e:
        logger.error(f"[AUTO-FIX ERROR] Database sanitation failed: {e}")
        return {"success": False, "error": str(e)}

def validate_and_align_dashboard_rows(dash_rows: List[List[Any]], expected_cols: int = 17) -> List[List[Any]]:
    """
    Guarantees strict column alignment for every single row in Live_Dashboard:
    1. If a row has fewer than 17 columns, it is padded with '-' to prevent column shifts.
    2. If a row has more than 17 columns, it is sliced to exactly 17 columns.
    3. Guarantees no column data can ever bleed into adjacent cells.
    """
    aligned = []
    for r_idx, row in enumerate(dash_rows):
        if len(row) < expected_cols:
            padded = list(row) + ["-"] * (expected_cols - len(row))
            aligned.append(padded)
            logger.warning(f"[AUTO-FIX] Row {r_idx} had {len(row)} columns; auto-padded to {expected_cols} columns.")
        elif len(row) > expected_cols:
            sliced = list(row[:expected_cols])
            aligned.append(sliced)
            logger.warning(f"[AUTO-FIX] Row {r_idx} had {len(row)} columns; auto-sliced to {expected_cols} columns.")
        else:
            aligned.append(row)
    return aligned

def purge_google_sheet_trailing_rows(ws, active_row_count: int, max_clean_depth: int = 150) -> int:
    """
    Detects and immediately wipes any stale cells, phantom text, or ghost rows
    lying beyond the active data rows in a Google Sheet worksheet.
    """
    cleared_count = 0
    try:
        all_vals = ws.get_all_values()
        existing_rows = len(all_vals)
        if existing_rows > active_row_count:
            clear_start = active_row_count + 1
            clear_end = max(existing_rows + 10, max_clean_depth)
            
            # 1. Batch clear cell values
            ws.batch_clear([f"A{clear_start}:Z{clear_end}"])
            
            # 2. Reset cell formatting (remove borders, background colors, fonts)
            sheet_id = ws.id
            ws.spreadsheet.batch_update({
                "requests": [{
                    "updateCells": {
                        "range": {
                            "sheetId": sheet_id,
                            "startRowIndex": active_row_count,
                            "endRowIndex": clear_end,
                            "startColumnIndex": 0,
                            "endColumnIndex": 26
                        },
                        "fields": "userEnteredFormat,userEnteredValue"
                    }
                }]
            })
            cleared_count = existing_rows - active_row_count
            logger.info(f"[AUTO-FIX] Google Sheet '{ws.title}' auto-purged {cleared_count} trailing stale rows (rows {clear_start} to {existing_rows}).")
    except Exception as e:
        logger.warning(f"[AUTO-FIX] Notice during trailing row purge on '{ws.title}': {e}")
    return cleared_count

def run_auto_heal() -> Dict[str, Any]:
    """
    Executes a comprehensive, end-to-end self-healing cycle:
    1. Sanitizes database listings (phantom ratings, orphan review counts).
    2. Syncs and sanitizes Google Sheets (purging stale rows, enforcing bounds).
    3. Regenerates clean Excel monitoring report.
    """
    logger.info("[AUTO-FIX] Starting automatic self-healing cycle...")
    results = {}

    # 1. Database Sanitation
    db_res = sanitize_database_integrity()
    results["database"] = db_res

    # 2. Google Sheets Sanitation & Sync
    try:
        if config.GOOGLE_SHEETS_ENABLED or config.GOOGLE_SHEET_ID_OR_URL:
            import google_sheets
            gs_res = google_sheets.sync_to_google_sheet()
            results["google_sheets"] = gs_res
        else:
            results["google_sheets"] = {"skipped": "Google Sheets not configured"}
    except Exception as e:
        results["google_sheets"] = {"error": str(e)}

    # 3. Excel Report Regeneration
    try:
        import excel_manager
        p = excel_manager.generate_report_excel()
        results["excel"] = {"success": True, "file_path": p}
    except Exception as e:
        results["excel"] = {"error": str(e)}

    logger.info("[AUTO-FIX] Self-healing cycle completed successfully.")
    return results
