import os
from pathlib import Path
from dotenv import load_dotenv

# Load .env if present
load_dotenv()

BASE_DIR = Path(__file__).resolve().parent

# File paths
DEFAULT_EXCEL_PATH = os.getenv("MASTER_EXCEL_PATH", str(BASE_DIR / "master_clothing_listings.xlsx"))
OUTPUT_EXCEL_PATH = os.getenv("OUTPUT_EXCEL_PATH", str(BASE_DIR / "amazon_monitoring_report.xlsx"))
DATABASE_PATH = os.getenv("DATABASE_PATH", str(BASE_DIR / "monitor.db"))

# Brand & Seller Settings
BRAND_NAME = os.getenv("BRAND_NAME", "DemoApparel").strip()
AUTHORIZED_SELLER = os.getenv("AUTHORIZED_SELLER", "Authorized Retail Partner").strip()
COMPANY_SELLER = os.getenv("COMPANY_SELLER", "Brand Storefront").strip() # Secondary Storefront Seller

# Monitoring settings
SCAN_INTERVAL_MINUTES = int(os.getenv("SCAN_INTERVAL_MINUTES", "30")) # Default 30 min check
PRICE_TOLERANCE = float(os.getenv("PRICE_TOLERANCE", "5.0")) # ₹5 tolerance band
DEAL_TOLERANCE = float(os.getenv("DEAL_TOLERANCE", "5.0"))
ASP_TOLERANCE = float(os.getenv("ASP_TOLERANCE", "5.0"))
CONCURRENT_WORKERS = int(os.getenv("CONCURRENT_WORKERS", "6")) # Concurrent scan worker pool size
DELAY_BETWEEN_REQUESTS = float(os.getenv("DELAY_BETWEEN_REQUESTS", "0.4")) # Polite delay

# Email Alert Configuration (SMTP / Gmail App Password)
EMAIL_NOTIFICATIONS_ENABLED = os.getenv("EMAIL_NOTIFICATIONS_ENABLED", "false").lower() in ("true", "1", "yes")
SMTP_HOST = os.getenv("SMTP_HOST", "smtp.gmail.com")
SMTP_PORT = int(os.getenv("SMTP_PORT", "587"))
SMTP_USER = os.getenv("SMTP_USER", "")
SMTP_PASS = os.getenv("SMTP_PASS", "")
ALERT_RECIPIENT_EMAIL = os.getenv("ALERT_RECIPIENT_EMAIL", "")

# Google Sheets Live Sync Configuration
GOOGLE_SHEETS_ENABLED = os.getenv("GOOGLE_SHEETS_ENABLED", "false").lower() in ("true", "1", "yes")
GOOGLE_SHEET_ID_OR_URL = os.getenv("GOOGLE_SHEET_ID_OR_URL", "")
GOOGLE_SERVICE_ACCOUNT_FILE = os.getenv("GOOGLE_SERVICE_ACCOUNT_FILE", "service_account.json")

# WhatsApp Alert Configuration (CallMeBot - 100% Free)
CALLMEBOT_ENABLED = os.getenv("CALLMEBOT_ENABLED", "false").lower() in ("true", "1", "yes")
CALLMEBOT_PHONE = os.getenv("CALLMEBOT_PHONE", "") # Format: 919876543210
CALLMEBOT_API_KEY = os.getenv("CALLMEBOT_API_KEY", "")

# Telegram Alert Configuration
TELEGRAM_ENABLED = os.getenv("TELEGRAM_ENABLED", "false").lower() in ("true", "1", "yes")
TELEGRAM_BOT_TOKEN = os.getenv("TELEGRAM_BOT_TOKEN", "")
TELEGRAM_CHAT_ID = os.getenv("TELEGRAM_CHAT_ID", "")

# 24/7 Render Keep-Alive Configuration
SECONDARY_PING_URL = os.getenv("SECONDARY_PING_URL", "")
MAIN_SERVER_URL = os.getenv("MAIN_SERVER_URL", "")
KEEP_ALIVE_INTERVAL_MINUTES = int(os.getenv("KEEP_ALIVE_INTERVAL_MINUTES", "12"))

# Server Port
PORT = int(os.getenv("PORT", "8000"))
HOST = os.getenv("HOST", "0.0.0.0")
