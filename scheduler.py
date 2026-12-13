import logging
import urllib.request
from datetime import datetime, timedelta
from apscheduler.schedulers.background import BackgroundScheduler
from apscheduler.triggers.interval import IntervalTrigger

import config
import scanner
import auto_fixer

logger = logging.getLogger("scheduler")
scheduler = BackgroundScheduler()

def keep_alive_ping_job():
    """
    Sends keep-alive pings to prevent Render free-tier instance from sleeping.
    Ping loop:
    1. Pings the secondary companion server (if configured).
    2. Pings own /ping endpoint (if MAIN_SERVER_URL is configured).
    """
    targets = []
    if config.SECONDARY_PING_URL:
        targets.append(("Secondary Companion", config.SECONDARY_PING_URL))
    if config.MAIN_SERVER_URL:
        self_ping = f"{config.MAIN_SERVER_URL.rstrip('/')}/ping"
        targets.append(("Self Ping", self_ping))

    for name, url in targets:
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "RenderKeepAlive/1.0"})
            with urllib.request.urlopen(req, timeout=10) as resp:
                logger.info(f"Keep-Alive ping to {name} ({url}) returned HTTP {resp.status}")
        except Exception as e:
            logger.warning(f"Keep-Alive ping to {name} ({url}) failed: {e}")

def start_scheduler():
    # 1. Periodic Amazon Scraping Job (First sweep runs 15s after startup, then every interval)
    interval_minutes = max(config.SCAN_INTERVAL_MINUTES, 10)
    first_run = datetime.now() + timedelta(seconds=15)
    scheduler.add_job(
        scanner.run_full_scan,
        trigger=IntervalTrigger(minutes=interval_minutes),
        next_run_time=first_run,
        id="amazon_scan_job",
        name=f"Amazon ASIN Price & Mapping Sweep (every {interval_minutes}m)",
        replace_existing=True
    )
    logger.info(f"Scheduled Amazon scan every {interval_minutes} minutes (initial sweep in 15 seconds).")

    # 2. Render 24/7 Keep-Alive Ping Job (every 12 minutes)
    scheduler.add_job(
        keep_alive_ping_job,
        trigger=IntervalTrigger(minutes=config.KEEP_ALIVE_INTERVAL_MINUTES),
        id="render_keep_alive_job",
        name=f"Render Keep-Alive Pinger (every {config.KEEP_ALIVE_INTERVAL_MINUTES}m)",
        replace_existing=True
    )
    logger.info(f"Scheduled Keep-Alive ping every {config.KEEP_ALIVE_INTERVAL_MINUTES} minutes.")

    # 3. Automated Self-Healing & Integrity Auto-Fix Job (every 30 minutes, initial check in 30 seconds)
    auto_heal_start = datetime.now() + timedelta(seconds=30)
    scheduler.add_job(
        auto_fixer.run_auto_heal,
        trigger=IntervalTrigger(minutes=30),
        next_run_time=auto_heal_start,
        id="auto_healing_job",
        name="Automated Self-Healing & Stale Row Auto-Fixer (every 30m)",
        replace_existing=True
    )
    logger.info("Scheduled Automated Self-Healing & Integrity Auto-Fixer every 30 minutes (initial run in 30s).")

    scheduler.start()

def stop_scheduler():
    if scheduler.running:
        scheduler.shutdown()
