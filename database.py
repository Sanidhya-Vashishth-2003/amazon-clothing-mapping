import sqlite3
import datetime
from datetime import timezone, timedelta
from pathlib import Path
from typing import List, Dict, Any, Optional
from collections import defaultdict
import re
import config

IST = timezone(timedelta(hours=5, minutes=30))

def get_ist_now() -> str:
    """Returns the current date and time formatted in Indian Standard Time (IST, UTC+5:30)."""
    return datetime.datetime.now(IST).strftime("%Y-%m-%d %H:%M:%S")

def get_connection() -> sqlite3.Connection:
    Path(config.DATABASE_PATH).parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(config.DATABASE_PATH, timeout=30.0)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL;")
    conn.execute("PRAGMA busy_timeout=5000;")
    return conn

def init_db():
    with get_connection() as conn:
        conn.executescript("""
        CREATE TABLE IF NOT EXISTS listings (
            listing_id TEXT PRIMARY KEY,
            seller_sku TEXT NOT NULL,
            asin TEXT NOT NULL,
            parent_sku TEXT NOT NULL,
            style TEXT,
            size TEXT,
            title TEXT,
            cost_sheet_match TEXT,
            cost REAL DEFAULT 0,
            tax_rate REAL DEFAULT 0,
            total_cost REAL DEFAULT 0,
            asp REAL DEFAULT 0,
            deal_price REAL DEFAULT 0,
            listing_price REAL DEFAULT 0,
            is_duplicate INTEGER DEFAULT 0,
            duplicate_details TEXT,
            live_price REAL,
            price_status TEXT DEFAULT 'PENDING',
            stock_status TEXT DEFAULT 'PENDING',
            buybox_seller TEXT DEFAULT 'Unknown',
            mapping_status TEXT DEFAULT 'PENDING',
            has_issue INTEGER DEFAULT 0,
            issue_summary TEXT,
            last_checked_at TEXT,
            raw_url TEXT
        );

        CREATE INDEX IF NOT EXISTS idx_listings_asin ON listings(asin);
        CREATE INDEX IF NOT EXISTS idx_listings_parent ON listings(parent_sku);
        CREATE INDEX IF NOT EXISTS idx_listings_sku ON listings(seller_sku);
        CREATE INDEX IF NOT EXISTS idx_listings_size ON listings(size);

        CREATE TABLE IF NOT EXISTS change_log (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            timestamp TEXT NOT NULL,
            seller_sku TEXT,
            asin TEXT NOT NULL,
            parent_sku TEXT,
            size TEXT,
            event_type TEXT NOT NULL,
            old_value TEXT,
            new_value TEXT,
            severity TEXT DEFAULT 'WARNING',
            details TEXT
        );

        CREATE TABLE IF NOT EXISTS scan_history (
            scan_id INTEGER PRIMARY KEY AUTOINCREMENT,
            started_at TEXT NOT NULL,
            completed_at TEXT,
            total_listings INTEGER DEFAULT 0,
            scanned_asins INTEGER DEFAULT 0,
            live_count INTEGER DEFAULT 0,
            oos_count INTEGER DEFAULT 0,
            above_asp_count INTEGER DEFAULT 0,
            deal_lower_count INTEGER DEFAULT 0,
            hijacked_count INTEGER DEFAULT 0,
            duplicate_count INTEGER DEFAULT 0,
            status TEXT DEFAULT 'RUNNING',
            notes TEXT
        );

        CREATE TABLE IF NOT EXISTS app_settings (
            key TEXT PRIMARY KEY,
            value TEXT
        );

        CREATE TABLE IF NOT EXISTS style_comments (
            parent_sku TEXT PRIMARY KEY,
            comment TEXT,
            updated_at TEXT
        );

        CREATE VIEW IF NOT EXISTS asins AS SELECT * FROM listings;
        """)
        conn.commit()

        # Migrate change_log table if upgrading from legacy schema
        cursor = conn.cursor()
        cursor.execute("PRAGMA table_info(change_log);")
        cl_cols = [col[1] for col in cursor.fetchall()]
        for col_name in ["seller_sku", "parent_sku", "size", "style"]:
            if col_name not in cl_cols:
                try:
                    conn.execute(f"ALTER TABLE change_log ADD COLUMN {col_name} TEXT;")
                except Exception:
                    pass

        # Migrate scan_history table if upgrading from legacy schema
        cursor.execute("PRAGMA table_info(scan_history);")
        sh_cols = [col[1] for col in cursor.fetchall()]
        for col_name, c_type in [
            ("total_listings", "INTEGER DEFAULT 0"),
            ("above_asp_count", "INTEGER DEFAULT 0"),
            ("deal_lower_count", "INTEGER DEFAULT 0"),
            ("duplicate_count", "INTEGER DEFAULT 0")
        ]:
            if col_name not in sh_cols:
                try:
                    conn.execute(f"ALTER TABLE scan_history ADD COLUMN {col_name} {c_type};")
                except Exception:
                    pass

        # Migrate listings table for star rating and review count
        cursor.execute("PRAGMA table_info(listings);")
        l_cols = [col[1] for col in cursor.fetchall()]
        for col_name, c_type in [
            ("rating", "REAL DEFAULT 0"),
            ("review_count", "INTEGER DEFAULT 0")
        ]:
            if col_name not in l_cols:
                try:
                    conn.execute(f"ALTER TABLE listings ADD COLUMN {col_name} {c_type};")
                except Exception:
                    pass
        conn.commit()

def upsert_master_listings(listings_data: List[Dict[str, Any]], sync_mode: str = "merge") -> Dict[str, int]:
    """
    Insert, update, or sync base listings metadata from Excel.
    
    Modes:
      - 'merge' (default): Inserts new SKUs, updates modified prices/details for existing SKUs.
      - 'replace': Full catalog sync. Adds new, updates modified, and deletes any SKUs removed from the Excel file.
      
    Returns statistics dict: {'inserted': int, 'updated': int, 'deleted': int, 'total': int}
    """
    now_iso = get_ist_now()
    inserted = 0
    updated = 0
    deleted = 0

    with get_connection() as conn:
        cursor = conn.cursor()
        cursor.execute("SELECT listing_id, seller_sku, asin, title, asp, deal_price FROM listings")
        existing_rows = cursor.fetchall()
        existing_by_sku = {r["seller_sku"]: r for r in existing_rows if r["seller_sku"]}
        existing_by_lid = {r["listing_id"]: r for r in existing_rows if r["listing_id"]}

        seen_skus = set()

        for item in listings_data:
            sku = item.get("seller_sku")
            lid = item.get("listing_id")
            asin = item.get("asin")

            matched = None
            if sku and sku in existing_by_sku:
                matched = existing_by_sku[sku]
            elif lid and lid in existing_by_lid:
                matched = existing_by_lid[lid]

            if matched:
                # Update existing record, preserving scan history
                target_lid = matched["listing_id"]
                conn.execute("""
                    UPDATE listings SET
                        seller_sku = ?,
                        asin = ?,
                        parent_sku = ?,
                        style = ?,
                        size = ?,
                        title = ?,
                        cost_sheet_match = ?,
                        cost = ?,
                        tax_rate = ?,
                        total_cost = ?,
                        asp = ?,
                        deal_price = ?,
                        listing_price = ?,
                        is_duplicate = ?,
                        duplicate_details = ?,
                        raw_url = ?
                    WHERE listing_id = ?
                """, (
                    sku or matched["seller_sku"],
                    asin or matched["asin"],
                    item.get("parent_sku"),
                    item.get("style"),
                    item.get("size"),
                    item.get("title") or matched["title"],
                    item.get("cost_sheet_match"),
                    item.get("cost", 0.0),
                    item.get("tax_rate", 0.0),
                    item.get("total_cost", 0.0),
                    item.get("asp", 0.0),
                    item.get("deal_price", 0.0),
                    item.get("listing_price", 0.0),
                    item.get("is_duplicate", 0),
                    item.get("duplicate_details", ""),
                    item.get("raw_url", f"https://www.amazon.in/dp/{asin}"),
                    target_lid
                ))
                updated += 1
                if sku:
                    seen_skus.add(sku)
                elif matched["seller_sku"]:
                    seen_skus.add(matched["seller_sku"])
            else:
                # Insert brand new listing
                new_lid = lid if lid else f"LID_{sku}_{asin}"
                conn.execute("""
                    INSERT INTO listings (
                        listing_id, seller_sku, asin, parent_sku, style, size, title,
                        cost_sheet_match, cost, tax_rate, total_cost, asp, deal_price, listing_price,
                        is_duplicate, duplicate_details, raw_url, stock_status, price_status, buybox_seller, mapping_status
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'PENDING', 'PENDING', 'Unknown', 'PENDING')
                """, (
                    new_lid,
                    sku,
                    asin,
                    item.get("parent_sku"),
                    item.get("style"),
                    item.get("size"),
                    item.get("title", f"{config.BRAND_NAME} Listing {sku}"),
                    item.get("cost_sheet_match"),
                    item.get("cost", 0.0),
                    item.get("tax_rate", 0.0),
                    item.get("total_cost", 0.0),
                    item.get("asp", 0.0),
                    item.get("deal_price", 0.0),
                    item.get("listing_price", 0.0),
                    item.get("is_duplicate", 0),
                    item.get("duplicate_details", ""),
                    item.get("raw_url", f"https://www.amazon.in/dp/{asin}")
                ))
                inserted += 1
                if sku:
                    seen_skus.add(sku)

        # Handle removals if 'replace' mode selected
        if sync_mode == "replace":
            for old in existing_rows:
                old_sku = old["seller_sku"]
                if old_sku and old_sku not in seen_skus:
                    conn.execute("DELETE FROM listings WHERE listing_id = ?", (old["listing_id"],))
                    conn.execute("""
                        INSERT INTO change_log (
                            timestamp, seller_sku, asin, parent_sku, size,
                            event_type, old_value, new_value, severity, details
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """, (
                        now_iso, old_sku, old["asin"], "", "",
                        "CATALOG_REMOVED", "Active in Catalog", "Removed", "WARNING",
                        f"SKU {old_sku} (ASIN {old['asin']}) was removed from catalog during full sync."
                    ))
                    deleted += 1

        conn.commit()

    return {
        "inserted": inserted,
        "updated": updated,
        "deleted": deleted,
        "total": len(listings_data)
    }

# Alias for backwards compatibility
upsert_master_asins = upsert_master_listings

def get_unique_asins_to_scan() -> List[Dict[str, Any]]:
    """Returns unique ASINs to check on Amazon, avoiding duplicate network calls."""
    with get_connection() as conn:
        rows = conn.execute("""
            SELECT asin, MAX(asp) as asp, MAX(deal_price) as deal_price,
                   COUNT(listing_id) as listing_count,
                   GROUP_CONCAT(seller_sku, ', ') as skus
            FROM listings
            GROUP BY asin
            ORDER BY asin ASC
        """).fetchall()
        return [dict(r) for r in rows]

def update_asin_live_result(asin: str, result: Dict[str, Any]) -> List[Dict[str, Any]]:
    """
    Updates all listings matching this ASIN with live scraped data.
    Detects changes, flags size/price/seller issues, and generates change_log events.
    Returns list of newly detected issues/events.
    """
    detected_events = []
    now_iso = get_ist_now()

    with get_connection() as conn:
        cursor = conn.execute("SELECT * FROM listings WHERE asin = ?", (asin,))
        old_rows = cursor.fetchall()

        if not old_rows:
            return []

        # If rate limited or transient error, preserve historical data
        if result.get("is_error"):
            conn.execute("""
                UPDATE listings SET
                    last_checked_at = ?,
                    issue_summary = CASE 
                        WHEN issue_summary IS NULL OR issue_summary = 'OK' 
                        THEN 'Fetch Rate Limited - Will retry next scan' 
                        ELSE issue_summary 
                    END
                WHERE asin = ?
            """, (now_iso, asin))
            conn.commit()
            return []

        new_live_price = result.get("live_price")
        new_stock_status = result.get("stock_status") or "PENDING"
        new_seller = result.get("buybox_seller") or "Unknown"
        new_rating = float(result.get("rating") or 0.0)
        new_reviews = int(result.get("review_count") or 0)

        # Preserve valid title
        res_title = result.get("title")

        tol = config.PRICE_TOLERANCE
        auth_seller = config.AUTHORIZED_SELLER.lower()
        comp_seller = config.COMPANY_SELLER.lower()

        # Update each matching listing row (handles duplicate SKUs mapped to same ASIN)
        for old in old_rows:
            listing_id = old["listing_id"]
            sku = old["seller_sku"]
            parent_sku = old["parent_sku"]
            size = old["size"]
            asp = old["asp"] or 0.0
            deal_price = old["deal_price"] or asp

            # Title
            if res_title and res_title not in ("Unknown Title", "Page Not Found", "Fetch Error / Rate Limited", ""):
                item_title = res_title
            else:
                item_title = old["title"] or f"Listing {sku}"

            # Preserve price if temporarily hidden but stock is LIVE
            cur_price = new_live_price
            if cur_price is None and new_stock_status not in ("OUT_OF_STOCK", "NOT_FOUND"):
                cur_price = old["live_price"]

            # Mapping classification:
            # 1. Authorized Retail -> AUTHORIZED
            # 2. Secondary Company Seller -> COMPANY_SELLER
            # 3. Third-party -> MAPPED_BY_OTHER
            seller_lower = new_seller.lower().strip()
            if new_stock_status in ("OUT_OF_STOCK", "NOT_FOUND") and (new_seller in ("Unknown", "None", "") or not new_seller):
                mapping_status = "NO_BUYBOX"
            elif auth_seller in seller_lower:
                mapping_status = "AUTHORIZED"
            elif comp_seller in seller_lower:
                mapping_status = "COMPANY_SELLER"
            elif new_seller not in ("Unknown", "None", ""):
                mapping_status = "MAPPED_BY_OTHER"
            else:
                mapping_status = "UNKNOWN"

            # Price status classification:
            # 1. Price > ASP + tol -> SELLING_ABOVE_ASP (Critical issue for user!)
            # 2. Price < Deal - tol -> BELOW_DEAL (Deal Mismatch)
            # 3. Match Deal / Match ASP
            if new_stock_status in ("OUT_OF_STOCK", "NOT_FOUND") and cur_price is None:
                price_status = new_stock_status
            elif cur_price is None:
                price_status = "NO_PRICE"
            else:
                if asp > 0 and cur_price > (asp + tol):
                    price_status = "SELLING_ABOVE_ASP"
                elif deal_price > 0 and cur_price < (deal_price - tol):
                    price_status = "BELOW_DEAL"
                elif deal_price > 0 and abs(cur_price - deal_price) <= tol:
                    price_status = "MATCH_DEAL"
                elif asp > 0 and abs(cur_price - asp) <= tol:
                    price_status = "MATCH_ASP"
                else:
                    price_status = "PRICE_MISMATCH"

            has_issue = 0
            issues = []

            # 1. Price Checks
            if price_status == "SELLING_ABOVE_ASP":
                has_issue = 1
                diff = round(cur_price - asp, 1)
                issues.append(f"Price > ASP: Live ₹{cur_price} exceeds Target ASP ₹{asp} (+₹{diff})")
                if old["price_status"] != "SELLING_ABOVE_ASP" or old["live_price"] != cur_price:
                    detected_events.append({
                        "timestamp": now_iso,
                        "seller_sku": sku,
                        "asin": asin,
                        "parent_sku": parent_sku,
                        "size": size,
                        "event_type": "SELLING_ABOVE_ASP",
                        "old_value": f"₹{old['live_price']}" if old["live_price"] else "N/A",
                        "new_value": f"₹{cur_price}",
                        "severity": "CRITICAL",
                        "details": f"Selling price ₹{cur_price} is HIGHER than target ASP ₹{asp} by ₹{diff} on size {size}."
                    })
            elif price_status == "BELOW_DEAL":
                has_issue = 1
                diff = round(deal_price - cur_price, 1)
                issues.append(f"Price < Deal: Live ₹{cur_price} is below Deal ₹{deal_price} (-₹{diff})")
                if old["price_status"] != "BELOW_DEAL" or old["live_price"] != cur_price:
                    detected_events.append({
                        "timestamp": now_iso,
                        "seller_sku": sku,
                        "asin": asin,
                        "parent_sku": parent_sku,
                        "size": size,
                        "event_type": "BELOW_DEAL",
                        "old_value": f"₹{old['live_price']}" if old["live_price"] else "N/A",
                        "new_value": f"₹{cur_price}",
                        "severity": "CRITICAL",
                        "details": f"Selling price ₹{cur_price} is lower than target deal price ₹{deal_price} by ₹{diff} on size {size}."
                    })
            elif price_status == "PRICE_MISMATCH":
                has_issue = 1
                issues.append(f"Price Mismatch: Live ₹{cur_price} (Target ASP ₹{asp}, Deal ₹{deal_price})")

            # 2. Buybox Hijacking Check
            if mapping_status == "MAPPED_BY_OTHER":
                has_issue = 1
                issues.append(f"Buybox Won by Third-Party '{new_seller}' (Expected Authorized or Company Seller)")
                if old["mapping_status"] != "MAPPED_BY_OTHER" or old["buybox_seller"] != new_seller:
                    detected_events.append({
                        "timestamp": now_iso,
                        "seller_sku": sku,
                        "asin": asin,
                        "parent_sku": parent_sku,
                        "size": size,
                        "event_type": "BUYBOX_HIJACKED",
                        "old_value": old["buybox_seller"] or "None",
                        "new_value": new_seller,
                        "severity": "CRITICAL",
                        "details": f"Buybox hijacked by third-party seller '{new_seller}' on size {size} (SKU {sku})."
                    })

            # 3. Stock Status Check
            if new_stock_status == "OUT_OF_STOCK":
                has_issue = 1
                issues.append(f"Size {size} Out of Stock / Currently Unavailable")
                if old["stock_status"] != "OUT_OF_STOCK":
                    detected_events.append({
                        "timestamp": now_iso,
                        "seller_sku": sku,
                        "asin": asin,
                        "parent_sku": parent_sku,
                        "size": size,
                        "event_type": "SIZE_OUT_OF_STOCK",
                        "old_value": old["stock_status"] or "UNKNOWN",
                        "new_value": "OUT_OF_STOCK",
                        "severity": "WARNING",
                        "details": f"Size {size} (SKU {sku}) is Currently Unavailable on Amazon India."
                    })
            elif new_stock_status == "NOT_FOUND":
                has_issue = 1
                issues.append(f"Size {size} Suppressed / 404 Dog Page")
                if old["stock_status"] != "NOT_FOUND":
                    detected_events.append({
                        "timestamp": now_iso,
                        "seller_sku": sku,
                        "asin": asin,
                        "parent_sku": parent_sku,
                        "size": size,
                        "event_type": "SUPPRESSED_404",
                        "old_value": old["stock_status"] or "UNKNOWN",
                        "new_value": "NOT_FOUND",
                        "severity": "CRITICAL",
                        "details": f"Listing suppressed by Amazon (404 Dog Page) for size {size}."
                    })

            # 4. Duplicate Listing Note
            if old["is_duplicate"] == 1:
                issues.append(f"Duplicate Listing: {old['duplicate_details']}")

            # 5. Resolved event
            if old["has_issue"] == 1 and has_issue == 0:
                detected_events.append({
                    "timestamp": now_iso,
                    "seller_sku": sku,
                    "asin": asin,
                    "parent_sku": parent_sku,
                    "size": size,
                    "event_type": "RESOLVED",
                    "old_value": old["issue_summary"],
                    "new_value": "All checks passed",
                    "severity": "INFO",
                    "details": f"All issues resolved for size {size}. Live price ₹{cur_price}, Seller '{new_seller}'."
                })

            issue_summary = " | ".join(issues) if issues else "OK"

            # Update this specific listing
            conn.execute("""
                UPDATE listings SET
                    title = ?,
                    live_price = ?,
                    price_status = ?,
                    stock_status = ?,
                    buybox_seller = ?,
                    mapping_status = ?,
                    has_issue = ?,
                    issue_summary = ?,
                    last_checked_at = ?,
                    rating = CASE WHEN ? > 0 THEN ? ELSE rating END,
                    review_count = CASE WHEN ? > 0 THEN ? ELSE review_count END
                WHERE listing_id = ?
            """, (
                item_title,
                cur_price,
                price_status,
                new_stock_status,
                new_seller,
                mapping_status,
                has_issue,
                issue_summary,
                now_iso,
                new_rating,
                new_rating,
                new_reviews,
                new_reviews,
                listing_id
            ))

        # Insert change log events
        for ev in detected_events:
            conn.execute("""
                INSERT INTO change_log (
                    timestamp, seller_sku, asin, parent_sku, size,
                    event_type, old_value, new_value, severity, details
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                ev["timestamp"],
                ev.get("seller_sku"),
                ev["asin"],
                ev.get("parent_sku"),
                ev.get("size"),
                ev["event_type"],
                ev["old_value"],
                ev["new_value"],
                ev["severity"],
                ev["details"]
            ))

        conn.commit()

    return detected_events

def get_dashboard_summary() -> Dict[str, Any]:
    tol = config.PRICE_TOLERANCE
    with get_connection() as conn:
        total_listings = conn.execute("SELECT COUNT(*) FROM listings").fetchone()[0]
        unique_asins = conn.execute("SELECT COUNT(DISTINCT asin) FROM listings").fetchone()[0]
        unique_styles = conn.execute("SELECT COUNT(DISTINCT parent_sku) FROM listings").fetchone()[0]
        
        live_count = conn.execute("SELECT COUNT(*) FROM listings WHERE stock_status = 'LIVE'").fetchone()[0]
        oos_count = conn.execute("SELECT COUNT(*) FROM listings WHERE stock_status = 'OUT_OF_STOCK'").fetchone()[0]
        not_found_count = conn.execute("SELECT COUNT(*) FROM listings WHERE stock_status = 'NOT_FOUND'").fetchone()[0]
        
        above_asp_count = conn.execute("""
            SELECT COUNT(*) FROM listings 
            WHERE live_price IS NOT NULL AND live_price > 0 AND asp > 0 AND live_price > (asp + ?)
        """, (tol,)).fetchone()[0]
        
        deal_lower_count = conn.execute("""
            SELECT COUNT(*) FROM listings 
            WHERE live_price IS NOT NULL AND live_price > 0 AND deal_price > 0 AND live_price < (deal_price - ?)
        """, (tol,)).fetchone()[0]
        
        mismatch_count = conn.execute("SELECT COUNT(*) FROM listings WHERE price_status IN ('PRICE_MISMATCH', 'SELLING_ABOVE_ASP', 'BELOW_DEAL')").fetchone()[0]
        hijacked_count = conn.execute("SELECT COUNT(*) FROM listings WHERE mapping_status = 'MAPPED_BY_OTHER'").fetchone()[0]
        authorized_count = conn.execute("SELECT COUNT(*) FROM listings WHERE mapping_status = 'AUTHORIZED'").fetchone()[0]
        company_seller_count = conn.execute("SELECT COUNT(*) FROM listings WHERE mapping_status = 'COMPANY_SELLER'").fetchone()[0]
        duplicate_count = conn.execute("SELECT COUNT(*) FROM listings WHERE is_duplicate = 1").fetchone()[0]
        total_issues = conn.execute("SELECT COUNT(*) FROM listings WHERE has_issue = 1").fetchone()[0]
        last_checked = conn.execute("SELECT MAX(last_checked_at) FROM listings").fetchone()[0]

        # Calculate Partial OOS styles: styles where some sizes are LIVE but at least 1 size is OOS
        partial_oos_count = conn.execute("""
            SELECT COUNT(*) FROM (
                SELECT parent_sku 
                FROM listings 
                WHERE size != 'PARENT'
                GROUP BY parent_sku
                HAVING SUM(CASE WHEN stock_status = 'LIVE' THEN 1 ELSE 0 END) > 0
                   AND SUM(CASE WHEN stock_status IN ('OUT_OF_STOCK', 'NOT_FOUND') THEN 1 ELSE 0 END) > 0
            )
        """).fetchone()[0]

        return {
            "total_listings": total_listings,
            "total_asins": total_listings, # For backwards compatibility with UI
            "unique_asins": unique_asins,
            "unique_styles": unique_styles,
            "live_count": live_count,
            "oos_count": oos_count,
            "not_found_count": not_found_count,
            "above_asp_count": above_asp_count,
            "deal_lower_count": deal_lower_count,
            "mismatch_count": mismatch_count,
            "hijacked_count": hijacked_count,
            "authorized_count": authorized_count,
            "company_seller_count": company_seller_count,
            "duplicate_count": duplicate_count,
            "partial_oos_count": partial_oos_count,
            "total_issues": total_issues,
            "last_checked_at": last_checked or "Never"
        }

def get_listings_list(
    filter_type: Optional[str] = None,
    size: Optional[str] = None,
    style: Optional[str] = None,
    search: Optional[str] = None,
    limit: int = 2000,
    offset: int = 0
) -> List[Dict[str, Any]]:
    tol = config.PRICE_TOLERANCE
    query = "SELECT * FROM listings WHERE 1=1"
    params = []

    if filter_type == "above_asp":
        query += f" AND live_price IS NOT NULL AND live_price > 0 AND asp > 0 AND live_price > (asp + {tol})"
    elif filter_type == "deal_lower":
        query += f""" AND live_price IS NOT NULL AND live_price > 0 AND (
            (deal_price > 0 AND live_price < (deal_price - {tol}))
            OR
            (asp > 0 AND live_price > (asp + {tol}))
        )"""
    elif filter_type == "issues":
        query += " AND has_issue = 1"
    elif filter_type == "price_mismatch":
        query += " AND price_status IN ('PRICE_MISMATCH', 'SELLING_ABOVE_ASP', 'BELOW_DEAL')"
    elif filter_type == "hijacked":
        query += " AND mapping_status = 'MAPPED_BY_OTHER'"
    elif filter_type == "company":
        query += " AND mapping_status = 'COMPANY_SELLER'"
    elif filter_type == "authorized":
        query += " AND mapping_status = 'AUTHORIZED'"
    elif filter_type == "oos":
        query += " AND stock_status IN ('OUT_OF_STOCK', 'NOT_FOUND')"
    elif filter_type == "live":
        query += " AND stock_status = 'LIVE'"
    elif filter_type == "duplicates":
        query += " AND is_duplicate = 1"
    elif filter_type == "partial_oos":
        query += """ AND parent_sku IN (
            SELECT parent_sku FROM listings 
            WHERE size != 'PARENT'
            GROUP BY parent_sku
            HAVING SUM(CASE WHEN stock_status = 'LIVE' THEN 1 ELSE 0 END) > 0
               AND SUM(CASE WHEN stock_status IN ('OUT_OF_STOCK', 'NOT_FOUND') THEN 1 ELSE 0 END) > 0
        )"""

    if size and size.upper() != "ALL":
        query += " AND UPPER(size) = ?"
        params.append(size.upper().strip())

    if style and style.upper() != "ALL":
        query += " AND (UPPER(style) = ? OR UPPER(parent_sku) LIKE ?)"
        params.extend([style.upper().strip(), f"%{style.upper().strip()}%"])

    if search:
        query += " AND (asin LIKE ? OR seller_sku LIKE ? OR parent_sku LIKE ? OR title LIKE ? OR buybox_seller LIKE ?)"
        wildcard = f"%{search.strip()}%"
        params.extend([wildcard, wildcard, wildcard, wildcard, wildcard])

    query += " ORDER BY has_issue DESC, parent_sku ASC, size ASC LIMIT ? OFFSET ?"
    params.extend([limit, offset])

    with get_connection() as conn:
        rows = conn.execute(query, params).fetchall()
        result = []
        for r in rows:
            d = dict(r)
            lp = d.get("live_price")
            dp = d.get("deal_price") or 0.0
            asp = d.get("asp") or 0.0

            # Deal Active / Inactive
            if lp is not None and dp > 0 and abs(lp - dp) <= tol:
                d["deal_active"] = "Active"
            else:
                d["deal_active"] = "Inactive"

            # Deal Mismatch (selling lower than deal OR higher than ASP)
            is_deal_mismatch = False
            if lp is not None and lp > 0:
                if dp > 0 and lp < (dp - tol):
                    is_deal_mismatch = True
                if asp > 0 and lp > (asp + tol):
                    is_deal_mismatch = True

            d["is_deal_lower"] = is_deal_mismatch
            d["mismatch_in_deal"] = "Deal Mismatch" if is_deal_mismatch else ""
            result.append(d)
        return result

# Alias for backwards compatibility
get_asins_list = get_listings_list

def get_style_comments() -> Dict[str, str]:
    with get_connection() as conn:
        rows = conn.execute("SELECT parent_sku, comment FROM style_comments").fetchall()
        return {r["parent_sku"]: r["comment"] for r in rows if r["comment"]}

def get_style_comments_detail() -> Dict[str, Dict[str, Any]]:
    with get_connection() as conn:
        rows = conn.execute("SELECT parent_sku, comment, updated_at FROM style_comments").fetchall()
        return {r["parent_sku"]: {"comment": r["comment"], "updated_at": r["updated_at"]} for r in rows}

def save_style_comment(parent_sku: str, comment: str):
    now_iso = get_ist_now()
    with get_connection() as conn:
        conn.execute("""
            INSERT INTO style_comments (parent_sku, comment, updated_at)
            VALUES (?, ?, ?)
            ON CONFLICT(parent_sku) DO UPDATE SET
                comment = excluded.comment,
                updated_at = excluded.updated_at
        """, (parent_sku, comment.strip(), now_iso))
        conn.commit()

def save_all_style_comments(comments: Dict[str, str]):
    now_iso = get_ist_now()
    with get_connection() as conn:
        for p_sku, c_text in comments.items():
            if c_text and c_text.strip():
                conn.execute("""
                    INSERT INTO style_comments (parent_sku, comment, updated_at)
                    VALUES (?, ?, ?)
                    ON CONFLICT(parent_sku) DO UPDATE SET
                        comment = excluded.comment,
                        updated_at = excluded.updated_at
                """, (p_sku, c_text.strip(), now_iso))
        conn.commit()

def extract_clean_color_code(parent_sku: str, style: str, cost_match: str) -> str:
    color = ""
    if parent_sku.startswith(style) and len(parent_sku) > len(style):
        color = parent_sku[len(style):].lstrip("_-")
    elif "_" in parent_sku:
        color = parent_sku.split("_", 1)[1]
    elif "-" in parent_sku:
        color = parent_sku.split("-", 1)[1]

    m = re.search(r'\(([^)]+)\)', cost_match or "")
    if m:
        paren = m.group(1).strip()
        if not paren.lower().startswith("your"):
            return f"{color} ({paren})" if color else paren

    if color:
        return color
    if cost_match and "no cost" not in cost_match.lower():
        return cost_match
    return "Main"

def get_style_matrix_summary() -> List[Dict[str, Any]]:
    """
    Returns aggregated style-and-size matrix data:
    Each style/parent has Comment, Master SKU, Color/Fabric Code, Live Status,
    Buybox, Target ASP, Target Deal, per-size status & cost, overall Size Status,
    Last Update, and Amazon Link.
    """
    tol = config.PRICE_TOLERANCE
    comments_map = get_style_comments()
    ALL_SIZES = ["XS", "S", "M", "L", "XL"]

    with get_connection() as conn:
        rows = conn.execute("""
            SELECT * FROM listings 
            ORDER BY parent_sku ASC, 
                     CASE size 
                        WHEN 'XXS' THEN 0
                        WHEN 'XS' THEN 1 
                        WHEN 'S' THEN 2 
                        WHEN 'M' THEN 3 
                        WHEN 'L' THEN 4 
                        WHEN 'XL' THEN 5 
                        WHEN 'XXL' THEN 6 
                        WHEN '2XL' THEN 6 
                        WHEN '3XL' THEN 7 
                        ELSE 8 
                     END
        """).fetchall()

        grouped = defaultdict(lambda: {
            "parent_sku": "",
            "style": "",
            "title": "",
            "cost_sheet_match": "",
            "asp": 0.0,
            "deal_price": 0.0,
            "sizes": {},
            "has_issue": False,
            "has_duplicate": False,
            "sellers": set(),
            "last_checked_at": None,
            "first_asin": "",
            "rating": 0.0,
            "review_count": 0
        })

        for r in rows:
            p = r["parent_sku"]
            sz = r["size"]
            g = grouped[p]
            g["parent_sku"] = p
            g["style"] = r["style"]
            if not g["title"]:
                g["title"] = r["title"]
            if not g["cost_sheet_match"]:
                g["cost_sheet_match"] = r["cost_sheet_match"]
            if r["asp"] > 0 and g["asp"] == 0:
                g["asp"] = r["asp"]
            if r["deal_price"] > 0 and g["deal_price"] == 0:
                g["deal_price"] = r["deal_price"]
            if r["is_duplicate"]:
                g["has_duplicate"] = True
            if r["has_issue"]:
                g["has_issue"] = True
            if r["buybox_seller"] and r["buybox_seller"] not in ("Unknown", "None", ""):
                g["sellers"].add(r["buybox_seller"])
            if r["last_checked_at"] and (not g["last_checked_at"] or r["last_checked_at"] > g["last_checked_at"]):
                g["last_checked_at"] = r["last_checked_at"]
            if not g["first_asin"] and r["asin"]:
                g["first_asin"] = r["asin"]
            try:
                rt = float(r["rating"] or 0.0)
                rc = int(r["review_count"] or 0)
                if rc > 0 and rt > 0:
                    if rc > g["review_count"] or (rc == g["review_count"] and rt > g["rating"]):
                        g["review_count"] = rc
                        g["rating"] = rt
            except Exception:
                pass

            g["sizes"][sz] = {
                "sku": r["seller_sku"],
                "asin": r["asin"],
                "listing_id": r["listing_id"],
                "stock_status": r["stock_status"] or "PENDING",
                "live_price": r["live_price"],
                "price_status": r["price_status"] or "PENDING",
                "buybox_seller": r["buybox_seller"] or "Unknown",
                "mapping_status": r["mapping_status"] or "PENDING",
                "has_issue": r["has_issue"],
                "issue_summary": r["issue_summary"],
                "is_duplicate": r["is_duplicate"]
            }

        matrix_list = []

        for p_sku, data in grouped.items():
            sizes_dict = data["sizes"]
            child_sizes = [s for s in sizes_dict.keys() if s != "PARENT"]
            total_sizes = len(child_sizes)

            # Skip parent binding SKUs that have no size variations (as requested by user)
            if total_sizes == 0:
                continue

            live_sizes = [s for s in child_sizes if sizes_dict[s]["stock_status"] == "LIVE"]
            oos_sizes = [s for s in child_sizes if sizes_dict[s]["stock_status"] in ("OUT_OF_STOCK", "NOT_FOUND")]
            above_asp_sizes = [s for s in child_sizes if sizes_dict[s]["live_price"] and data["asp"] > 0 and sizes_dict[s]["live_price"] > (data["asp"] + tol)]
            hijacked_sizes = [s for s in child_sizes if sizes_dict[s]["mapping_status"] == "MAPPED_BY_OTHER"]

            # 1. Master SKU & Color/Fabric Code
            master_sku = data["style"] or (p_sku.split("_")[0] if "_" in p_sku else p_sku)
            color_code = extract_clean_color_code(p_sku, master_sku, data.get("cost_sheet_match"))

            # 2. Live Status (Col 4)
            if len(live_sizes) > 0:
                live_status = "Live"
            elif total_sizes == 0 and sizes_dict.get("PARENT", {}).get("stock_status") == "LIVE":
                live_status = "Live"
            else:
                live_status = "Not Live"

            # 3. Overall Size Health Status (Col 16)
            if total_sizes == 0:
                parent_info = sizes_dict.get("PARENT", {})
                status_display = f"Parent Listing ({parent_info.get('stock_status', 'PENDING')})"
                status_color = "orange"
                health = parent_info.get("stock_status", "PENDING")
            elif len(live_sizes) == total_sizes and not above_asp_sizes and not hijacked_sizes:
                status_display = "All size live"
                status_color = "green"
                health = "HEALTHY_ALL_LIVE"
            elif len(oos_sizes) == total_sizes:
                status_display = "All OOS"
                status_color = "red"
                health = "ALL_SIZES_OOS"
            elif len(live_sizes) > 0:
                ordered_live = sorted(live_sizes, key=lambda s: ALL_SIZES.index(s) if s in ALL_SIZES else 99)
                status_display = f"{', '.join(ordered_live)} live"
                status_color = "orange"
                health = "PARTIAL_OOS"
            else:
                status_display = "Pending"
                status_color = "orange"
                health = "CHECK_PENDING"

            # 4. Buy Box Winner & Color Code
            if data["sellers"]:
                buybox_winner = ", ".join(sorted(data["sellers"]))
            else:
                buybox_winner = "Unknown"

            bb_lower = buybox_winner.lower()
            auth_l = config.AUTHORIZED_SELLER.lower()
            comp_l = config.COMPANY_SELLER.lower()
            if auth_l and auth_l in bb_lower:
                buybox_color = "green"
            elif comp_l and comp_l in bb_lower:
                buybox_color = "orange"
            else:
                buybox_color = "red"

            # 4b. Price Status (Equal Deal -> Green, Equal ASP -> Aesthetic Orange, Mismatch -> Red)
            live_prices = [sizes_dict[s]["live_price"] for s in live_sizes if sizes_dict[s].get("live_price") is not None]
            if not live_prices and total_sizes == 0 and sizes_dict.get("PARENT", {}).get("live_price") is not None:
                live_prices = [sizes_dict["PARENT"]["live_price"]]

            target_deal = data["deal_price"] or 0.0
            target_asp = data["asp"] or 0.0

            if not live_prices:
                if len(oos_sizes) == total_sizes and total_sizes > 0:
                    price_status_display = "All OOS"
                    price_status_color = "red"
                else:
                    price_status_display = "Pending"
                    price_status_color = "orange"
            else:
                avg_price = sum(live_prices) / len(live_prices)
                price_spread = max(live_prices) - min(live_prices)

                if target_deal > 0 and abs(avg_price - target_deal) <= tol and price_spread <= tol:
                    price_status_display = "Equal Deal"
                    price_status_color = "green"
                elif target_asp > 0 and abs(avg_price - target_asp) <= tol and price_spread <= tol:
                    price_status_display = "Equal ASP"
                    price_status_color = "orange"
                else:
                    price_status_display = "Price Mismatch"
                    price_status_color = "red"

            # 5. Amazon Link
            first_asin = data["first_asin"] or (sizes_dict.get("PARENT", {}).get("asin") if "PARENT" in sizes_dict else "")
            amazon_link = f"https://www.amazon.in/dp/{first_asin}" if first_asin else ""

            # Flatten sizes for matrix
            for sz in ALL_SIZES:
                if sz in sizes_dict:
                    sz_data = sizes_dict[sz]
                    stk = sz_data["stock_status"]
                    lp = sz_data["live_price"]
                    # If live, price is live_price; if OOS, display OOS with target ASP
                    if stk == "LIVE" and lp:
                        display_val = f"₹{lp:.0f}"
                    elif stk in ("OUT_OF_STOCK", "NOT_FOUND"):
                        display_val = f"OOS (₹{data['asp']:.0f})" if data["asp"] > 0 else "OOS"
                    elif stk == "LIVE":
                        display_val = f"₹{data['asp']:.0f}" if data["asp"] > 0 else "LIVE"
                    else:
                        display_val = stk

                    data[f"size_{sz}"] = {
                        "exists": True,
                        "stock": stk,
                        "price": lp or data["asp"],
                        "display_val": display_val,
                        "seller": sz_data["buybox_seller"],
                        "sku": sz_data["sku"],
                        "asin": sz_data["asin"]
                    }
                else:
                    data[f"size_{sz}"] = {"exists": False, "display_val": "-"}

            # Rating and Reviews (strictly require genuine rating AND review count > 0; otherwise "-")
            r_val = float(data.get("rating") or 0.0)
            c_val = int(data.get("review_count") or 0)
            if r_val > 0 and c_val > 0:
                rating_display = f"⭐ {r_val:.1f} ({c_val})"
            else:
                r_val = 0.0
                c_val = 0
                rating_display = "-"
            data["rating"] = r_val
            data["review_count"] = c_val
            data["rating_display"] = rating_display

            data["comment"] = comments_map.get(p_sku, "")
            data["master_sku"] = master_sku
            data["color_code"] = color_code
            data["live_status"] = live_status
            data["buybox_winner"] = buybox_winner
            data["buybox_color"] = buybox_color
            data["price_status"] = price_status_display
            data["price_status_color"] = price_status_color
            data["status_display"] = status_display
            data["status_color"] = status_color
            data["health_status"] = health
            data["last_update"] = data["last_checked_at"] or "Pending"
            data["amazon_link"] = amazon_link
            data["total_sizes"] = total_sizes
            data["live_sizes_count"] = len(live_sizes)
            data["oos_sizes"] = oos_sizes
            data["above_asp_sizes"] = above_asp_sizes
            data["sellers_display"] = buybox_winner

            matrix_list.append(data)

        # Sort: Issues first, then parent_sku
        matrix_list.sort(key=lambda x: (not x["has_issue"], x["parent_sku"]))
        return matrix_list

def get_change_log(limit: int = 200) -> List[Dict[str, Any]]:
    with get_connection() as conn:
        rows = conn.execute("""
            SELECT * FROM change_log 
            ORDER BY id DESC 
            LIMIT ?
        """, (limit,)).fetchall()
        return [dict(row) for row in rows]

def start_scan_history(total_listings: int) -> int:
    now_iso = get_ist_now()
    with get_connection() as conn:
        cursor = conn.execute("""
            INSERT INTO scan_history (started_at, total_listings, status)
            VALUES (?, ?, 'RUNNING')
        """, (now_iso, total_listings))
        conn.commit()
        return cursor.lastrowid

def finish_scan_history(scan_id: int, summary: Dict[str, Any]):
    now_iso = get_ist_now()
    with get_connection() as conn:
        conn.execute("""
            UPDATE scan_history SET
                completed_at = ?,
                scanned_asins = ?,
                live_count = ?,
                oos_count = ?,
                above_asp_count = ?,
                deal_lower_count = ?,
                hijacked_count = ?,
                duplicate_count = ?,
                status = 'COMPLETED'
            WHERE scan_id = ?
        """, (
            now_iso,
            summary.get("unique_asins", 0),
            summary.get("live_count", 0),
            summary.get("oos_count", 0),
            summary.get("above_asp_count", 0),
            summary.get("deal_lower_count", 0),
            summary.get("hijacked_count", 0),
            summary.get("duplicate_count", 0),
            scan_id
        ))
        conn.commit()

def get_setting(key: str, default: str = "") -> str:
    with get_connection() as conn:
        row = conn.execute("SELECT value FROM app_settings WHERE key = ?", (key,)).fetchone()
        return row[0] if row else default

def set_setting(key: str, value: str):
    with get_connection() as conn:
        conn.execute("INSERT OR REPLACE INTO app_settings (key, value) VALUES (?, ?)", (key, value))
        conn.commit()

# Demo catalog pipeline SKUs (synthetic placeholders — replace via uploaded Excel or config)
PIPELINE_MASTER_SKUS = [
    "DEMO-TEE-101", "DEMO-SHIRT-102", "DEMO-JACKET-103", "DEMO-POLO-104", "DEMO-HOODIE-105",
    "DEMO-KURTA-106", "DEMO-CHINOS-107", "DEMO-DENIM-108", "DEMO-HENLEY-109", "DEMO-SWEATER-110"
]

def get_future_pipeline_skus() -> List[Dict[str, Any]]:
    """
    Returns the catalog pipeline containing sample active and planned apparel SKUs.
    Returns status: 'Active on Amazon' vs 'Planned for Future Listing'.
    """
    matrix = get_style_matrix_summary()
    by_master = defaultdict(list)
    for m in matrix:
        by_master[m["master_sku"]].append(m)

    pipeline = []
    for s in PIPELINE_MASTER_SKUS:
        is_active = s in by_master
        variations = by_master.get(s, [])
        colors = [v["color_code"] for v in variations if v.get("color_code") and v["color_code"] != "Main"]
        
        asp = 0.0
        deal = 0.0
        live_count = 0
        total_sizes = 0
        
        if is_active:
            for v in variations:
                if v.get("asp") and v["asp"] > 0 and asp == 0:
                    asp = v["asp"]
                if v.get("deal_price") and v["deal_price"] > 0 and deal == 0:
                    deal = v["deal_price"]
                live_count += v.get("live_sizes_count", 0)
                total_sizes += v.get("total_sizes", 0)

        style_num = s.replace("DEMO-", "")
        
        pipeline.append({
            "master_sku": s,
            "style_code": style_num,
            "status": "Active on Amazon" if is_active else "Planned for Future Listing",
            "status_color": "green" if is_active else "purple",
            "variations_count": len(colors) if is_active else 0,
            "colors_summary": ", ".join(colors) if colors else ("Single Style" if is_active else "Pending Launch"),
            "asp": asp,
            "deal_price": deal,
            "sizes": "XS, S, M, L, XL",
            "stage": "Live 24/7 Monitoring" if is_active else "Future Listing Pipeline",
            "notes": ""
        })
    return pipeline
