# Amazon Clothing Mapping — Apparel Price, Size & Buy Box Monitor

![Amazon Clothing Mapping Preview](./assets/preview.png)

A FastAPI monitoring engine and responsive web dashboard built to track apparel listings across Amazon India size variations (**XS, S, M, L, XL**), price bounds (**ASP & Deal Price**), **Buy Box seller status**, and **duplicate ASIN mappings**.

> **Demo Mode Included:** This repository contains **zero proprietary ASINs, SKUs, Google Sheets, or company spreadsheets**. On initial startup without an external master Excel workbook, `dummy_data.py` automatically seeds synthetic demo apparel styles (`DEMO-TEE-101`, `DEMO-SHIRT-102`, `DEMO-JACKET-103`) and fake ASINs (`B00DEMO101`–`B00DEMO305`) so you can run and explore every dashboard view immediately.

---

## Key Features

- **Apparel Style & Size Matrix**: Groups individual SKUs by parent garment style across **XS, S, M, L, XL** and highlights partial-size out-of-stock states (`PARTIAL_OOS`) automatically.
- **Duplicate ASIN Detection**: Flags multiple seller SKUs sharing the same ASIN while avoiding duplicate scrape requests.
- **Configurable Seller Auditing**: Compare live Buy Box winners against environment-configured `AUTHORIZED_SELLER` and `COMPANY_SELLER` values.
- **Excel Import/Export & Optional Google Sheets Sync**: Export formatted workbooks (`Live_Dashboard`, `All_Listings_Detailed`, `Change_Log`) or connect your own spreadsheet via a local `service_account.json` (git-ignored).
- **24/7 Keep-Alive Architecture**: Includes `render.yaml` and `companion_pinger.py` for scheduled checks and health pinging.

---

## Project Structure

```text
├── app.py                # FastAPI server, dashboard routes & REST API
├── dummy_data.py         # Synthetic apparel demo dataset (used when no Excel file is provided)
├── config.py             # Environment configuration loader
├── database.py           # SQLite schema, Style Matrix aggregation & Change Log
├── scraper.py            # Apparel price, size & seller parser
├── scanner.py            # Async/threaded unique ASIN scan coordinator
├── scheduler.py          # APScheduler periodic job runner
├── excel_manager.py      # Excel template parser & multi-sheet workbook exporter
├── google_sheets.py      # Optional Google Sheets batch sync
├── notifier.py           # Optional SMTP Email / WhatsApp / Telegram alerts
├── companion_pinger.py   # Optional keep-alive companion service
├── templates/index.html  # Responsive Tailwind monitoring dashboard
├── render.yaml           # Render multi-service blueprint
├── Procfile              # Process entry point
├── requirements.txt      # Python dependencies
└── .env.example          # Sample environment configuration template
```

---

## Quick Start

1. Install dependencies:
   ```bash
   pip install -r requirements.txt
   ```
2. *(Optional)* Copy `.env.example` to `.env` and fill in your own seller names, alerts, or Google Sheet settings.
3. Run the application (starts immediately with synthetic demo data if no Excel sheet is present):
   ```bash
   python app.py
   ```
4. Open `http://localhost:8000` in your browser, or upload your own catalog via **Upload Catalog (.xlsx)**.
