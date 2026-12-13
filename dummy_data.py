"""
Synthetic Apparel Demo Dataset for Amazon Clothing Mapping.
Replaces proprietary catalogs on first boot when no master Excel file is provided.
All ASINs, SKUs, titles, prices, and sellers below are 100% synthetic demo placeholders.
"""

import config
import database


def seed_dummy_listings():
    auth_seller = config.AUTHORIZED_SELLER
    comp_seller = config.COMPANY_SELLER
    now_iso = database.get_ist_now()

    demo_rows = [
        # Style 1: DEMO-TEE-101 (Healthy all-sizes live, Buy Box held by Authorized Partner)
        ("DEMO-TEE-101_XS", "B00DEMO101", "DEMO-TEE-101", "DEMO-TEE-101", "XS", "Classic Cotton Crewneck Tee - Grey (XS)", 599.0, 549.0, 549.0, "LIVE", auth_seller, "AUTHORIZED", "MATCH_DEAL", 0, ""),
        ("DEMO-TEE-101_S",  "B00DEMO102", "DEMO-TEE-101", "DEMO-TEE-101", "S",  "Classic Cotton Crewneck Tee - Grey (S)",  599.0, 549.0, 549.0, "LIVE", auth_seller, "AUTHORIZED", "MATCH_DEAL", 0, ""),
        ("DEMO-TEE-101_M",  "B00DEMO103", "DEMO-TEE-101", "DEMO-TEE-101", "M",  "Classic Cotton Crewneck Tee - Grey (M)",  599.0, 549.0, 549.0, "LIVE", auth_seller, "AUTHORIZED", "MATCH_DEAL", 0, ""),
        ("DEMO-TEE-101_L",  "B00DEMO104", "DEMO-TEE-101", "DEMO-TEE-101", "L",  "Classic Cotton Crewneck Tee - Grey (L)",  599.0, 549.0, 599.0, "LIVE", auth_seller, "AUTHORIZED", "MATCH_ASP",  0, ""),
        ("DEMO-TEE-101_XL", "B00DEMO105", "DEMO-TEE-101", "DEMO-TEE-101", "XL", "Classic Cotton Crewneck Tee - Grey (XL)", 599.0, 549.0, 549.0, "LIVE", auth_seller, "AUTHORIZED", "MATCH_DEAL", 0, ""),

        # Style 2: DEMO-SHIRT-102 (Partial Size OOS on XL + Secondary Brand Storefront)
        ("DEMO-SHIRT-102_XS", "B00DEMO201", "DEMO-SHIRT-102", "DEMO-SHIRT-102", "XS", "Breathable Linen Casual Shirt - Navy (XS)", 999.0, 899.0, 899.0, "LIVE", auth_seller, "AUTHORIZED", "MATCH_DEAL", 0, ""),
        ("DEMO-SHIRT-102_S",  "B00DEMO202", "DEMO-SHIRT-102", "DEMO-SHIRT-102", "S",  "Breathable Linen Casual Shirt - Navy (S)",  999.0, 899.0, 899.0, "LIVE", auth_seller, "AUTHORIZED", "MATCH_DEAL", 0, ""),
        ("DEMO-SHIRT-102_M",  "B00DEMO203", "DEMO-SHIRT-102", "DEMO-SHIRT-102", "M",  "Breathable Linen Casual Shirt - Navy (M)",  999.0, 899.0, 999.0, "LIVE", comp_seller, "COMPANY_SELLER", "MATCH_ASP", 0, ""),
        ("DEMO-SHIRT-102_L",  "B00DEMO204", "DEMO-SHIRT-102", "DEMO-SHIRT-102", "L",  "Breathable Linen Casual Shirt - Navy (L)",  999.0, 899.0, 899.0, "LIVE", auth_seller, "AUTHORIZED", "MATCH_DEAL", 0, ""),
        ("DEMO-SHIRT-102_XL", "B00DEMO205", "DEMO-SHIRT-102", "DEMO-SHIRT-102", "XL", "Breathable Linen Casual Shirt - Navy (XL)", 999.0, 899.0, None,  "OUT_OF_STOCK", "Unknown", "NO_BUYBOX", "OUT_OF_STOCK", 0, ""),

        # Style 3: DEMO-JACKET-103 (Duplicate ASIN on L + Third-Party Buy Box + Above ASP Alert)
        ("DEMO-JACKET-103_XS",    "B00DEMO301", "DEMO-JACKET-103", "DEMO-JACKET-103", "XS", "Structured Chore Jacket - Indigo (XS)", 1699.0, 1499.0, 1499.0, "LIVE", auth_seller, "AUTHORIZED", "MATCH_DEAL", 0, ""),
        ("DEMO-JACKET-103_S",     "B00DEMO302", "DEMO-JACKET-103", "DEMO-JACKET-103", "S",  "Structured Chore Jacket - Indigo (S)",  1699.0, 1499.0, 1499.0, "LIVE", auth_seller, "AUTHORIZED", "MATCH_DEAL", 0, ""),
        ("DEMO-JACKET-103_M",     "B00DEMO303", "DEMO-JACKET-103", "DEMO-JACKET-103", "M",  "Structured Chore Jacket - Indigo (M)",  1699.0, 1499.0, 1799.0, "LIVE", "ThirdParty Demo Seller", "MAPPED_BY_OTHER", "SELLING_ABOVE_ASP", 0, ""),
        ("DEMO-JACKET-103_L",     "B00DEMO304", "DEMO-JACKET-103", "DEMO-JACKET-103", "L",  "Structured Chore Jacket - Indigo (L)",  1699.0, 1499.0, 1499.0, "LIVE", auth_seller, "AUTHORIZED", "MATCH_DEAL", 1, "Duplicate ASIN shared with SKU: DEMO-JACKET-103_L_ALT"),
        ("DEMO-JACKET-103_L_ALT", "B00DEMO304", "DEMO-JACKET-103", "DEMO-JACKET-103", "L",  "Structured Chore Jacket - Indigo (L)",  1699.0, 1499.0, 1499.0, "LIVE", auth_seller, "AUTHORIZED", "MATCH_DEAL", 1, "Duplicate ASIN shared with SKU: DEMO-JACKET-103_L"),
        ("DEMO-JACKET-103_XL",    "B00DEMO305", "DEMO-JACKET-103", "DEMO-JACKET-103", "XL", "Structured Chore Jacket - Indigo (XL)", 1699.0, 1499.0, 1499.0, "LIVE", auth_seller, "AUTHORIZED", "MATCH_DEAL", 0, ""),
    ]

    with database.get_connection() as conn:
        for (sku, asin, parent_sku, style, size, title, asp, deal, live_price,
             stock_status, buybox_seller, mapping_status, price_status, is_dup, dup_details) in demo_rows:
            issues = []
            if stock_status == "OUT_OF_STOCK":
                issues.append("OUT_OF_STOCK")
            if price_status == "SELLING_ABOVE_ASP":
                issues.append(f"Selling > ASP ({live_price:.0f} > {asp:.0f})")
            if mapping_status == "MAPPED_BY_OTHER":
                issues.append(f"Hijacked Buy Box ({buybox_seller})")
            if is_dup:
                issues.append("Duplicate ASIN")

            conn.execute("""
                INSERT OR IGNORE INTO listings (
                    listing_id, seller_sku, asin, parent_sku, style, size, title,
                    cost_sheet_match, cost, tax_rate, total_cost, asp, deal_price, listing_price,
                    is_duplicate, duplicate_details, live_price, price_status, stock_status,
                    buybox_seller, mapping_status, has_issue, issue_summary, last_checked_at,
                    raw_url, rating, review_count
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                f"LID_{sku}_{asin}", sku, asin, parent_sku, style, size, title,
                "DEMO", round(asp * 0.45, 2), 0.05, round(asp * 0.50, 2),
                asp, deal, asp, is_dup, dup_details, live_price, price_status,
                stock_status, buybox_seller, mapping_status,
                1 if issues else 0, "; ".join(issues), now_iso,
                f"https://www.amazon.in/dp/{asin}", 4.3, 42
            ))

        sample_logs = [
            (now_iso, "DEMO-JACKET-103_M", "B00DEMO303", "DEMO-JACKET-103", "M", "BUYBOX_HIJACK", auth_seller, "ThirdParty Demo Seller", "CRITICAL", "Demo Buy Box alert on DEMO-JACKET-103_M"),
            (now_iso, "DEMO-JACKET-103_M", "B00DEMO303", "DEMO-JACKET-103", "M", "PRICE_ABOVE_ASP", "1499.0", "1799.0", "CRITICAL", "Live price exceeds target ASP (1799 > 1699)"),
            (now_iso, "DEMO-SHIRT-102_XL", "B00DEMO205", "DEMO-SHIRT-102", "XL", "OUT_OF_STOCK", "LIVE", "OUT_OF_STOCK", "WARNING", "Partial size OOS detected on size XL"),
        ]
        conn.executemany("""
            INSERT INTO change_log (
                timestamp, seller_sku, asin, parent_sku, size,
                event_type, old_value, new_value, severity, details
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, sample_logs)
        conn.commit()
    return len(demo_rows)
