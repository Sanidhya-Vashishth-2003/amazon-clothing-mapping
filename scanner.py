import time
import random
import threading
import logging
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import Dict, Any, List

import config
import database
import scraper
import notifier
import excel_manager
import auto_fixer

logger = logging.getLogger("scanner")

# Global scan status for UI
scan_state = {
    "is_running": False,
    "current_scan_id": None,
    "total": 0,
    "completed": 0,
    "issues_found": 0,
    "current_asin": "",
    "start_time": None,
    "last_completed_time": None,
    "error_message": None
}

scan_lock = threading.Lock()

def get_scan_status() -> Dict[str, Any]:
    with scan_lock:
        state = dict(scan_state)
        if state["is_running"] and state["total"] > 0:
            pct = round((state["completed"] / state["total"]) * 100, 1)
        elif state["total"] > 0 and state["completed"] == state["total"]:
            pct = 100.0
        else:
            pct = 0.0
        state["progress_percent"] = pct
        return state

def execute_single_asin_check(asin_item: Dict[str, Any]) -> List[Dict[str, Any]]:
    asin = asin_item["asin"]
    target_asp = asin_item.get("asp") or 0.0
    target_deal = asin_item.get("deal_price") or target_asp

    # Polite jitter delay
    time.sleep(random.uniform(config.DELAY_BETWEEN_REQUESTS * 0.8, config.DELAY_BETWEEN_REQUESTS * 1.4))

    try:
        live_result = scraper.check_asin(asin, target_asp, target_deal)
        new_events = database.update_asin_live_result(asin, live_result)
        return new_events
    except Exception as e:
        logger.error(f"Error checking ASIN {asin}: {e}")
        return []

def run_full_scan():
    """Executes a full sweep over all unique ASINs in the catalog."""
    global scan_state

    with scan_lock:
        if scan_state["is_running"]:
            logger.warning("Scan is already in progress. Skipping trigger.")
            return
        scan_state["is_running"] = True
        scan_state["completed"] = 0
        scan_state["issues_found"] = 0
        scan_state["error_message"] = None
        scan_state["start_time"] = database.get_ist_now()

    try:
        # Automated Self-Healing Guard: Pre-scan integrity check
        auto_fixer.sanitize_database_integrity()

        unique_asins = database.get_unique_asins_to_scan()
        total_unique = len(unique_asins)

        with scan_lock:
            scan_state["total"] = total_unique

        if total_unique == 0:
            logger.warning("No listings found to scan in database.")
            with scan_lock:
                scan_state["is_running"] = False
            return

        scan_id = database.start_scan_history(total_unique)
        with scan_lock:
            scan_state["current_scan_id"] = scan_id

        logger.info(f"Starting full sweep #{scan_id} for {total_unique} unique ASINs with {config.CONCURRENT_WORKERS} workers...")

        all_detected_events = []

        with ThreadPoolExecutor(max_workers=config.CONCURRENT_WORKERS) as executor:
            future_to_asin = {
                executor.submit(execute_single_asin_check, item): item["asin"] 
                for item in unique_asins
            }

            for future in as_completed(future_to_asin):
                asin = future_to_asin[future]
                events = []
                try:
                    events = future.result()
                    if events:
                        all_detected_events.extend(events)
                except Exception as ex:
                    logger.error(f"ASIN {asin} generated an exception: {ex}")

                with scan_lock:
                    scan_state["completed"] += 1
                    scan_state["current_asin"] = asin
                    if events:
                        scan_state["issues_found"] += len(events)

        # After scan completes
        summary = database.get_dashboard_summary()
        database.finish_scan_history(scan_id, summary)

        # 1. Update Excel report
        try:
            excel_manager.generate_report_excel()
            logger.info("Updated Excel monitoring report generated.")
        except Exception as e:
            logger.error(f"Failed to generate Excel report: {e}")

        # 2. Update Google Sheets in ONE single bulk call (zero quota rate-limit)
        try:
            if config.GOOGLE_SHEETS_ENABLED or config.GOOGLE_SHEET_ID_OR_URL:
                import google_sheets
                sync_res = google_sheets.sync_to_google_sheet()
                logger.info(f"Google Sheets sync: {sync_res.get('message')}")
        except Exception as e:
            logger.warning(f"Google Sheets auto-sync notice: {e}")

        # 3. Dispatch multi-channel alerts if issues were detected
        if all_detected_events:
            logger.info(f"Dispatching alerts for {len(all_detected_events)} new events...")
            notifier.dispatch_new_issues_alert(all_detected_events)

        logger.info(f"Sweep #{scan_id} completed successfully!")

    except Exception as e:
        logger.error(f"Fatal error during scan: {e}")
        with scan_lock:
            scan_state["error_message"] = str(e)
    finally:
        with scan_lock:
            scan_state["is_running"] = False
            scan_state["last_completed_time"] = database.get_ist_now()

def trigger_background_scan():
    """Starts the scan in a detached background thread."""
    if scan_state["is_running"]:
        return False
    thread = threading.Thread(target=run_full_scan, daemon=True)
    thread.start()
    return True
