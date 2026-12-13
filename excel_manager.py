import os
import re
import logging
import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from typing import List, Dict, Any
from pathlib import Path
from collections import Counter, defaultdict
import database
import config

logger = logging.getLogger("excel_manager")

def extract_size_and_parent(sku: str, item_name: str = ""):
    """Extracts variation size (XS, S, M, L, XL, etc.) and parent SKU from seller-sku."""
    sku = str(sku).strip()
    
    # 1. Trailing size: e.g. DEMO-TEE-101_L, DEMO-SHIRT-102_Blue_XS
    m = re.search(r'[-_](XS|S|M|L|XL|XXL|2XL|3XL|4XL|XXS|FREE)$', sku, re.IGNORECASE)
    if m:
        size = m.group(1).upper()
        parent_sku = sku[:m.start()].strip()
        return parent_sku, size
        
    # 2. Middle size: e.g. DEMO-SHIRT-L-NAVY -> Parent: DEMO-SHIRT_NAVY, Size: L
    m2 = re.search(r'[-_](XS|S|M|L|XL|XXL|2XL|3XL|4XL)[-_]', sku, re.IGNORECASE)
    if m2:
        size = m2.group(1).upper()
        parent_sku = (sku[:m2.start()] + "_" + sku[m2.end():]).strip("_")
        return parent_sku, size

    # 3. Check if parent listing (no size suffix)
    return sku, "PARENT"

def load_master_excel(file_path: str) -> List[Dict[str, Any]]:
    """Loads and normalizes listings from user's Excel file."""
    wb = openpyxl.load_workbook(file_path, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []

    # Map headers dynamically
    raw_headers = [str(c).strip() if c is not None else "" for c in rows[0]]
    header_map = {}
    for idx, h in enumerate(raw_headers):
        hl = h.lower()
        if "seller-sku" in hl or "seller_sku" in hl or hl == "sku":
            header_map["seller_sku"] = idx
        elif "asin" in hl:
            header_map["asin"] = idx
        elif "listing-id" in hl or "listing_id" in hl or "listing id" in hl:
            header_map["listing_id"] = idx
        elif "item-name" in hl or "title" in hl or "product name" in hl:
            header_map["title"] = idx
        elif "price" in hl and "deal" not in hl:
            header_map["price"] = idx
        elif "style" in hl:
            header_map["style"] = idx
        elif "cost sheet" in hl or "match" in hl:
            header_map["cost_sheet_match"] = idx
        elif "final cost" in hl or "total cost" in hl:
            header_map["total_cost"] = idx
        elif "cost" in hl:
            header_map["cost"] = idx
        elif "tax" in hl:
            header_map["tax_rate"] = idx
        elif "asp" in hl:
            header_map["asp"] = idx
        elif "deal" in hl:
            header_map["deal_price"] = idx
        elif "parent" in hl:
            header_map["parent_sku"] = idx
        elif "size" in hl:
            header_map["size"] = idx

    # First pass: collect ASINs to detect duplicates
    raw_asins = []
    for r in rows[1:]:
        if not r or not any(r):
            continue
        asin_idx = header_map.get("asin", 1)
        a_val = str(r[asin_idx]).strip() if asin_idx < len(r) and r[asin_idx] is not None else ""
        if a_val and a_val.lower() != "none" and len(a_val) >= 5:
            raw_asins.append(a_val)
    asin_counter = Counter(raw_asins)

    def get_float(row, key, default=0.0):
        idx = header_map.get(key)
        if idx is not None and idx < len(row) and row[idx] is not None:
            try:
                return float(row[idx])
            except (ValueError, TypeError):
                return default
        return default

    def get_str(row, key, default=""):
        idx = header_map.get(key)
        if idx is not None and idx < len(row) and row[idx] is not None:
            return str(row[idx]).strip()
        return default

    listings_data = []
    for r_idx, row in enumerate(rows[1:], start=2):
        if not row or not any(row):
            continue
        
        asin = get_str(row, "asin")
        if not asin or asin.lower() == "none" or len(asin) < 5:
            continue

        sku = get_str(row, "seller_sku", f"SKU_{asin}")
        listing_id = get_str(row, "listing_id", f"LID_{sku}_{asin}")
        title = get_str(row, "title", f"{config.BRAND_NAME} Listing {sku}")
        style_val = get_str(row, "style")
        cost_sheet = get_str(row, "cost_sheet_match")
        explicit_parent = get_str(row, "parent_sku")
        explicit_size = get_str(row, "size")

        parent_sku, size = extract_size_and_parent(sku, title)
        if explicit_size and explicit_size.upper() in ("XS", "S", "M", "L", "XL", "XXL", "2XL", "3XL", "PARENT", "FREE"):
            size = explicit_size.upper()
        if explicit_parent:
            parent_sku = explicit_parent
        if not style_val:
            style_val = parent_sku.split("_")[0] if "_" in parent_sku else parent_sku

        cost = get_float(row, "cost")
        tax_rate = get_float(row, "tax_rate")
        total_cost = get_float(row, "total_cost")
        asp = get_float(row, "asp")
        listing_price = get_float(row, "price")
        deal_price = get_float(row, "deal_price")

        if asp <= 0 and listing_price > 0:
            asp = listing_price
        if deal_price <= 0:
            deal_price = asp

        is_dup = 1 if asin_counter[asin] > 1 else 0
        dup_details = ""
        if is_dup:
            dup_details = f"Duplicate ASIN shared across multiple SKUs"

        listings_data.append({
            "listing_id": listing_id,
            "seller_sku": sku,
            "asin": asin,
            "parent_sku": parent_sku,
            "style": style_val,
            "size": size,
            "title": title,
            "cost_sheet_match": cost_sheet,
            "cost": cost,
            "tax_rate": tax_rate,
            "total_cost": total_cost,
            "asp": asp,
            "deal_price": deal_price,
            "listing_price": listing_price,
            "is_duplicate": is_dup,
            "duplicate_details": dup_details,
            "raw_url": f"https://www.amazon.in/dp/{asin}"
        })

    # Enrich duplicate details
    for item in listings_data:
        if item["is_duplicate"] == 1:
            partners = [x["seller_sku"] for x in listings_data if x["asin"] == item["asin"] and x["seller_sku"] != item["seller_sku"]]
            if partners:
                item["duplicate_details"] = f"Duplicate ASIN shared with SKU: {', '.join(partners)}"

    return listings_data

def sync_comments_from_existing_report(report_path: str):
    """
    Reads user-entered comments from the first column of the existing Excel file
    and persists them in SQLite so they remain intact on re-generation.
    """
    if not report_path or not os.path.exists(report_path):
        return
    try:
        wb = openpyxl.load_workbook(report_path, data_only=True)
        ws = None
        for name in ["Live_Dashboard", "Master_Style_Matrix", "Size_Wise_Stock_Matrix"]:
            if name in wb.sheetnames:
                ws = wb[name]
                break
        if not ws:
            ws = wb.active
        if not ws or ws.max_row < 2:
            return

        headers = [str(ws.cell(1, c).value or '').strip().lower() for c in range(1, ws.max_column + 1)]
        comment_col = None
        parent_key_col = None
        master_col = None
        color_col = None

        for idx, h in enumerate(headers, start=1):
            if "comment" in h:
                comment_col = idx
            elif "parent sku key" in h or "parent style sku" in h or "parent sku" in h:
                parent_key_col = idx
            elif "master sku" in h or h == "style code":
                master_col = idx
            elif "color" in h or "fabric" in h:
                color_col = idx

        if not comment_col:
            return

        file_mtime = os.path.getmtime(report_path)
        file_mtime_dt = datetime.datetime.fromtimestamp(file_mtime, tz=datetime.timezone(datetime.timedelta(hours=5, minutes=30)))
        file_mtime_str = file_mtime_dt.strftime("%Y-%m-%d %H:%M:%S")

        existing_db = database.get_style_comments_detail()

        comments_to_save = {}
        for r in range(2, ws.max_row + 1):
            c_val = str(ws.cell(r, comment_col).value or "").strip()
            if not c_val or c_val.lower() == "none":
                continue

            matched_p_sku = None
            if parent_key_col:
                matched_p_sku = str(ws.cell(r, parent_key_col).value or "").strip()

            if not matched_p_sku and master_col and color_col:
                m_val = str(ws.cell(r, master_col).value or "").strip()
                c_val_str = str(ws.cell(r, color_col).value or "").strip().split(" ")[0]
                matched_p_sku = f"{m_val}_{c_val_str}" if c_val_str != "Main" else m_val

            if matched_p_sku and c_val:
                # If database has a comment updated strictly after this Excel file was modified, preserve the DB comment!
                db_info = existing_db.get(matched_p_sku)
                if db_info and db_info.get("updated_at") and db_info["updated_at"] > file_mtime_str:
                    continue
                comments_to_save[matched_p_sku] = c_val

        if comments_to_save:
            database.save_all_style_comments(comments_to_save)
    except Exception as e:
        logger.warning(f"Could not read existing comments from {report_path}: {e}")

def generate_report_excel(output_path: str = None) -> str:
    """
    Generates an executive-grade, beautifully formatted Excel report matching exact requested design:
    Sheet 1: Live_Dashboard (Executive Style Matrix: Comment, Master SKU, Color/Fabric Code, Live Status, Buybox, Target ASP, Target Deal, XXS-3XL prices, Overall Status, Last Update, Amazon Link)
    Sheet 2: SKU_Listing_Details (All 418 individual SKU & ASIN variation listings with pricing, issues, stock status)
    Sheet 3: Change_Log (Chronological audit trail with exact IST Date & Time)
    """
    if not output_path:
        output_path = config.OUTPUT_EXCEL_PATH

    # 1. Recover existing user comments from previous file so they stay 100% intact!
    sync_comments_from_existing_report(output_path)

    wb = openpyxl.Workbook()
    wb.remove(wb.active) # Remove default sheet

    # Typography
    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_regular = Font(name="Calibri", size=10)
    font_bold = Font(name="Calibri", size=10, bold=True)
    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")

    crisp_border = Border(
        left=Side(style="thin", color="94A3B8"),
        right=Side(style="thin", color="94A3B8"),
        top=Side(style="thin", color="94A3B8"),
        bottom=Side(style="thin", color="94A3B8")
    )

    # Header Fills
    fill_header_navy = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid") # Dark Navy
    fill_header_bronze = PatternFill(start_color="B97034", end_color="B97034", fill_type="solid") # Warm Bronze / Amber
    fill_header_purple = PatternFill(start_color="4338CA", end_color="4338CA", fill_type="solid") # Indigo / Purple
    fill_header_teal = PatternFill(start_color="0F766E", end_color="0F766E", fill_type="solid") # Dark Teal

    # Badge Fills & Fonts
    # Vibrant Green (LIVE / Authorized Seller / All size live)
    fill_green = PatternFill(start_color="86EFAC", end_color="86EFAC", fill_type="solid")
    font_green = Font(name="Calibri", size=10, bold=True, color="14532D")

    # Soft Light Green (MATCH_ASP)
    fill_light_green = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
    font_light_green = Font(name="Calibri", size=10, bold=True, color="166534")

    # Soft Red (OUT_OF_STOCK / Not Live / All OOS / Hijacked)
    fill_red = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    font_red = Font(name="Calibri", size=10, bold=True, color="991B1B")

    # Light Orange (Secondary Storefront / Partial size live)
    fill_orange = PatternFill(start_color="FFEDD5", end_color="FFEDD5", fill_type="solid")
    font_orange = Font(name="Calibri", size=10, bold=True, color="9A3412")

    # Soft Amber (Duplicate Listings)
    fill_amber = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    font_amber = Font(name="Calibri", size=10, bold=True, color="92400E")

    # Plain White / Neutral
    fill_white = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    font_dark = Font(name="Calibri", size=10, color="334155")
    font_gray = Font(name="Calibri", size=10, color="94A3B8")
    fill_pending = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    font_pending = Font(name="Calibri", size=10, color="475569")

    # Whole row red fill for Live < Deal OR Live > ASP in SKU details
    fill_row_mismatch_red = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    font_row_red = Font(name="Calibri", size=10, color="991B1B")

    # =========================================================================
    # SHEET 1: LIVE_DASHBOARD (Executive Style Matrix Format - User Exact Design)
    # =========================================================================
    ws_dash = wb.create_sheet(title="Live_Dashboard")
    
    headers_dash = [
        "Comment",
        "Master SKU",
        "Color / Fabric Code",
        "Live Status",
        "Buy Box Winner",
        "Rating & Reviews",
        "Target ASP (₹)",
        "Target Deal (₹)",
        "Deal Status",
        "XS\n(Live Price)",
        "S\n(Live Price)",
        "M\n(Live Price)",
        "L\n(Live Price)",
        "XL\n(Live Price)",
        "Status",
        "Last Update Time & Date",
        "Amazon Link",
        "Parent SKU Key" # Hidden anchor for comment recovery
    ]
    ws_dash.append(headers_dash)
    ws_dash.row_dimensions[1].height = 48

    align_header = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for col_idx in range(1, len(headers_dash) + 1):
        cell = ws_dash.cell(row=1, column=col_idx)
        cell.font = font_header
        cell.alignment = align_header
        cell.border = crisp_border
        
        h_name = headers_dash[col_idx - 1]
        if "Deal Status" in h_name:
            cell.fill = fill_header_purple
        elif "ASP" in h_name or "Target Deal" in h_name:
            cell.fill = fill_header_bronze
        elif "Live Price" in h_name:
            cell.fill = fill_header_teal
        elif h_name == "Status":
            cell.fill = fill_header_teal
        elif "Update" in h_name:
            cell.fill = fill_header_purple
        elif "Rating" in h_name:
            cell.fill = fill_header_bronze
        elif h_name == "Comment":
            cell.fill = fill_header_navy
        else:
            cell.fill = fill_header_navy

    matrix_data = database.get_style_matrix_summary()
    ALL_SIZES = ["XS", "S", "M", "L", "XL"]

    # Fill for populated comments: bright soft amber background with bold dark amber text (stands out, never mixes)
    fill_comment_active = PatternFill(start_color="FEF9C3", end_color="FEF9C3", fill_type="solid")
    font_comment_active = Font(name="Calibri", size=10, bold=True, color="713F12")

    for r_idx, m in enumerate(matrix_data, start=2):
        ws_dash.row_dimensions[r_idx].height = 24

        row_vals = [
            m.get("comment", ""),
            m.get("master_sku", ""),
            m.get("color_code", ""),
            m.get("live_status", "Not Live"),
            m.get("buybox_winner", "Unknown"),
            m.get("rating_display", "-"),
            m.get("asp") or 0,
            m.get("deal_price") or 0,
            m.get("price_status", "Price Mismatch")
        ]

        # Size columns (XS to XL)
        for sz in ALL_SIZES:
            sz_info = m.get(f"size_{sz}", {})
            row_vals.append(sz_info.get("display_val", "-"))

        row_vals.append(m.get("status_display", "All OOS"))
        row_vals.append(m.get("last_update", "Pending"))
        row_vals.append(m.get("amazon_link", ""))
        row_vals.append(m.get("parent_sku", "")) # Col 18: Hidden anchor

        ws_dash.append(row_vals)

        # Style row cells
        for c_idx in range(1, len(row_vals) + 1):
            cell = ws_dash.cell(row=r_idx, column=c_idx)
            cell.font = font_regular
            cell.border = crisp_border
            if c_idx == 1:
                cell.alignment = align_left
            else:
                cell.alignment = align_center

        # Col 1: Comment (Vibrant bold style if populated so it stands out clearly)
        c_comm = ws_dash.cell(row=r_idx, column=1)
        comm_val = str(c_comm.value or "").strip()
        if comm_val and comm_val.lower() != "none":
            c_comm.fill = fill_comment_active
            c_comm.font = font_comment_active
        else:
            c_comm.fill = fill_white
            c_comm.font = font_regular

        # Col 2: Master SKU
        ws_dash.cell(row=r_idx, column=2).font = font_bold

        # Col 4: Live Status
        c_live = ws_dash.cell(row=r_idx, column=4)
        if m.get("live_status") == "Live":
            c_live.fill = fill_green; c_live.font = font_green
        else:
            c_live.fill = fill_red; c_live.font = font_red

        # Col 5: Buy Box Winner (Authorized -> Green, Company Storefront -> Orange, Others -> Red)
        c_bb = ws_dash.cell(row=r_idx, column=5)
        bb_col = m.get("buybox_color", "red")
        if bb_col == "green":
            c_bb.fill = fill_green; c_bb.font = font_green
        elif bb_col == "orange":
            c_bb.fill = fill_orange; c_bb.font = font_orange
        else:
            c_bb.fill = fill_red; c_bb.font = font_red

        # Col 6: Rating & Reviews (New!)
        c_rr = ws_dash.cell(row=r_idx, column=6)
        rr_str = str(c_rr.value or "")
        if "⭐" in rr_str or "(" in rr_str:
            c_rr.font = Font(name="Calibri", size=10, bold=True, color="92400E")

        # Col 9: Deal Status (Equal Deal -> Green, Equal ASP -> Aesthetic Orange, Mismatch/OOS -> Red)
        c_ps = ws_dash.cell(row=r_idx, column=9)
        ps_color = m.get("price_status_color", "red")
        if ps_color == "green":
            c_ps.fill = fill_green; c_ps.font = font_green
        elif ps_color == "orange":
            c_ps.fill = fill_orange; c_ps.font = font_orange
        else:
            c_ps.fill = fill_red; c_ps.font = font_red

        # Cols 10 to 14: Size Columns (XS to XL)
        for offset, sz in enumerate(ALL_SIZES):
            c_sz = ws_dash.cell(row=r_idx, column=10 + offset)
            sz_info = m.get(f"size_{sz}", {})
            asin = sz_info.get("asin")
            val = str(c_sz.value or "")

            # Cost works as direct clickable hyperlink to that specific SKU size on Amazon
            if asin and val and val != "-":
                c_sz.hyperlink = f"https://www.amazon.in/dp/{asin}"

            if "₹" in val and "OOS" not in val:
                c_sz.fill = fill_green
                c_sz.font = Font(name="Calibri", size=10, bold=True, color="14532D", underline="single" if asin else None)
            elif "OOS" in val or "404" in val or "NOT_FOUND" in val:
                c_sz.fill = fill_red
                c_sz.font = Font(name="Calibri", size=10, bold=True, color="991B1B", underline="single" if asin else None)
            elif val == "-":
                c_sz.fill = fill_white; c_sz.font = font_gray
            elif val == "PENDING":
                c_sz.fill = fill_pending; c_sz.font = font_pending

        # Col 15: Status (All size live -> Green, Semi size live -> Orange, All OOS -> Red)
        c_st = ws_dash.cell(row=r_idx, column=15)
        st_color = m.get("status_color", "orange")
        st_val = str(c_st.value or "").lower()
        if st_color == "green" or "all size live" in st_val:
            c_st.fill = fill_green; c_st.font = font_green
        elif st_color == "red" or "all oos" in st_val:
            c_st.fill = fill_red; c_st.font = font_red
        else:
            c_st.fill = fill_orange; c_st.font = font_orange

        # Col 17: Amazon Link (Clickable hyperlink)
        c_link = ws_dash.cell(row=r_idx, column=17)
        link_url = str(c_link.value or "")
        if link_url.startswith("http"):
            c_link.hyperlink = link_url
            c_link.font = Font(name="Calibri", size=10, color="2563EB", underline="single")

    # Column widths for Sheet 1 (Generous widths so all multi-line headers like 'Live Price' are 100% visible)
    dash_widths = {
        "A": 34,   # Comment
        "B": 18,   # Master SKU
        "C": 28,   # Color / Fabric Code
        "D": 16,   # Live Status
        "E": 24,   # Buy Box Winner
        "F": 20,   # Rating & Reviews
        "G": 18,   # Target ASP (₹)
        "H": 18,   # Target Deal (₹)
        "I": 20,   # Deal Status
        "J": 17.5, # XS (Live Price)
        "K": 17.5, # S (Live Price)
        "L": 17.5, # M (Live Price)
        "M": 17.5, # L (Live Price)
        "N": 17.5, # XL (Live Price)
        "O": 24,   # Status
        "P": 26,   # Last Update Time & Date
        "Q": 38,   # Amazon Link
    }
    for col_letter, width in dash_widths.items():
        ws_dash.column_dimensions[col_letter].width = width

    # Hide Column 18 (Parent SKU Key) so user sees only the 17 requested columns
    ws_dash.column_dimensions['R'].hidden = True
    ws_dash.freeze_panes = "A2"

    # =========================================================================
    # SHEET 2: SKU_LISTING_DETAILS (Detailed 18-Column Listing Breakdown)
    # =========================================================================
    ws_sku = wb.create_sheet(title="SKU_Listing_Details")
    headers_sku = [
        "Seller SKU",
        "Size",
        "Parent Style SKU",
        "ASIN",
        "Product Title",
        "Stock Status",
        "Buybox Winner",
        "Deal (Active / Inactive)",
        "Target ASP (₹)",
        "Target Deal (₹)",
        "Mismatch in Deal",
        "Live Selling Price (₹)",
        "Price Status",
        "Style All-Sizes Stock Status",
        "Duplicate Listing?",
        "Issue Summary",
        "Last Checked At",
        "Amazon Link"
    ]
    ws_sku.append(headers_sku)
    ws_sku.row_dimensions[1].height = 36

    for col_idx in range(1, len(headers_sku) + 1):
        cell = ws_sku.cell(row=1, column=col_idx)
        cell.font = font_header
        cell.alignment = align_center
        cell.border = crisp_border
        if col_idx in (9, 10, 11, 12):
            cell.fill = fill_header_bronze
        else:
            cell.fill = fill_header_navy

    all_raw_listings = database.get_listings_list(limit=5000)
    
    # Precalculate size breakdown strings
    parent_size_status = defaultdict(list)
    for it in all_raw_listings:
        if it.get("size") != "PARENT":
            p = it["parent_sku"]
            sz = it["size"]
            stk = it.get("stock_status") or "PENDING"
            lp = it.get("live_price")
            p_str = f" (₹{lp:.0f})" if lp else ""
            parent_size_status[p].append((sz, stk, p_str))

    style_stock_breakdown = {}
    for p, items in parent_size_status.items():
        total = len(items)
        live = sum(1 for sz, stk, p_str in items if stk == "LIVE")
        oos_list = [sz for sz, stk, p_str in items if stk in ("OUT_OF_STOCK", "NOT_FOUND")]
        detail_pills = " | ".join(f"{sz}:{stk}{p_str}" for sz, stk, p_str in sorted(items, key=lambda x: x[0]))
        summary = f"{live}/{total} Live" + (f" (OOS: {', '.join(oos_list)})" if oos_list else "")
        style_stock_breakdown[p] = f"{summary} [{detail_pills}]"

    for r_idx, item in enumerate(all_raw_listings, start=2):
        ws_sku.row_dimensions[r_idx].height = 24
        is_deal_mismatch = item.get("is_deal_lower", False)
        dup_str = f"YES ({item.get('duplicate_details', 'Shared ASIN')})" if item.get("is_duplicate") == 1 else "No"
        live_p_str = item["live_price"] if item["live_price"] is not None else "N/A"
        size_summary_str = style_stock_breakdown.get(item["parent_sku"], "-")

        row_vals = [
            item["seller_sku"],
            item["size"],
            item["parent_sku"],
            item["asin"],
            item["title"] or "",
            item["stock_status"] or "PENDING",
            item["buybox_seller"] or "Unknown",
            item["deal_active"],
            item["asp"] or 0,
            item["deal_price"] or 0,
            item["mismatch_in_deal"],
            live_p_str,
            item["price_status"] or "PENDING",
            size_summary_str,
            dup_str,
            item["issue_summary"] or "OK",
            item["last_checked_at"] or "Pending",
            item["raw_url"] or f"https://www.amazon.in/dp/{item['asin']}"
        ]
        ws_sku.append(row_vals)

        for c_idx in range(1, len(row_vals) + 1):
            cell = ws_sku.cell(row=r_idx, column=c_idx)
            cell.font = font_regular
            cell.border = crisp_border
            if c_idx in (1, 2, 3, 4, 6, 7, 8, 9, 10, 11, 12, 13, 15, 17):
                cell.alignment = align_center
            else:
                cell.alignment = align_left

            if is_deal_mismatch:
                cell.fill = fill_row_mismatch_red
                cell.font = font_row_red

        # Stock Status Badge
        c_stk = ws_sku.cell(row=r_idx, column=6)
        if item["stock_status"] == "LIVE":
            c_stk.fill = fill_green; c_stk.font = font_green
        elif item["stock_status"] in ("OUT_OF_STOCK", "NOT_FOUND"):
            c_stk.fill = fill_red; c_stk.font = font_red

        # Buybox Badge
        c_sel = ws_sku.cell(row=r_idx, column=7)
        sel_lower = str(item["buybox_seller"]).lower()
        auth_l = config.AUTHORIZED_SELLER.lower()
        comp_l = config.COMPANY_SELLER.lower()
        if auth_l and auth_l in sel_lower:
            c_sel.fill = fill_green; c_sel.font = font_green
        elif comp_l and comp_l in sel_lower:
            c_sel.fill = fill_orange; c_sel.font = font_orange
        elif sel_lower in ("unknown", "none", "", "pending"):
            c_sel.fill = fill_white; c_sel.font = font_dark
        else:
            c_sel.fill = fill_red; c_sel.font = font_red

        # Deal Active Badge
        c_deal = ws_sku.cell(row=r_idx, column=8)
        if item["deal_active"] == "Active":
            c_deal.fill = fill_green; c_deal.font = font_green
        else:
            c_deal.fill = fill_red; c_deal.font = font_red

        # Price Status Badge
        c_pr = ws_sku.cell(row=r_idx, column=13)
        pr_st = item["price_status"]
        if pr_st == "MATCH_DEAL":
            c_pr.fill = fill_green; c_pr.font = font_green
        elif pr_st == "MATCH_ASP":
            c_pr.fill = fill_light_green; c_pr.font = font_light_green
        elif pr_st in ("SELLING_ABOVE_ASP", "BELOW_DEAL", "PRICE_MISMATCH"):
            c_pr.fill = fill_red; c_pr.font = font_red

        # Duplicate Badge
        if item.get("is_duplicate") == 1:
            c_dup = ws_sku.cell(row=r_idx, column=15)
            c_dup.fill = fill_amber; c_dup.font = font_amber

        # Amazon Link
        c_link = ws_sku.cell(row=r_idx, column=18)
        link_url = str(c_link.value or "")
        if link_url.startswith("http"):
            c_link.hyperlink = link_url
            c_link.font = Font(name="Calibri", size=10, color="2563EB", underline="single")

    ws_sku.freeze_panes = "A2"
    for col in ws_sku.columns:
        max_len = max(len(str(cell.value or "")) for cell in col)
        col_letter = get_column_letter(col[0].column)
        ws_sku.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 48)

    # =========================================================================
    # SHEET 3: CHANGE_LOG (Chronological Audit Trail)
    # =========================================================================
    ws_log = wb.create_sheet(title="Change_Log")
    headers_log = [
        "Log ID", "Date & Time (IST)", "Seller SKU", "Size", "Style", "ASIN",
        "Event Type", "Previous Value", "New Value", "Severity", "Details"
    ]
    ws_log.append(headers_log)
    ws_log.row_dimensions[1].height = 36

    for col_idx in range(1, len(headers_log) + 1):
        cell = ws_log.cell(row=1, column=col_idx)
        cell.font = font_header
        cell.fill = fill_header_purple
        cell.alignment = align_center
        cell.border = crisp_border

    logs = database.get_change_log(limit=2000)
    for r_idx, log in enumerate(logs, start=2):
        ws_log.row_dimensions[r_idx].height = 24
        ws_log.append([
            log["id"],
            log["timestamp"],
            log.get("seller_sku") or "",
            log.get("size") or "",
            log.get("parent_sku") or "",
            log["asin"],
            log["event_type"],
            log["old_value"],
            log["new_value"],
            log["severity"],
            log["details"]
        ])

        for c_idx in range(1, len(headers_log) + 1):
            cell = ws_log.cell(row=r_idx, column=c_idx)
            cell.font = font_regular
            cell.border = crisp_border
            if c_idx in (1, 2, 4, 6, 7, 10):
                cell.alignment = align_center
            else:
                cell.alignment = align_left

            # Highlight severity
            if c_idx == 10:
                sev = log["severity"]
                if sev == "CRITICAL":
                    cell.fill = fill_red; cell.font = font_red
                elif sev == "WARNING":
                    cell.fill = fill_orange; cell.font = font_orange
                else:
                    cell.fill = fill_green; cell.font = font_green

    ws_log.freeze_panes = "A2"
    for col in ws_log.columns:
        max_len = max(len(str(cell.value or "")) for cell in col)
        col_letter = get_column_letter(col[0].column)
        ws_log.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 48)

    # =========================================================================
    # SHEET 4: FUTURE_PIPELINE (Master Catalog & Future Launch Pipeline)
    # =========================================================================
    ws_pipe = wb.create_sheet(title="Future_Pipeline")
    headers_pipe = [
        "Master SKU",
        "Style Code",
        "Catalog Status",
        "Active Variations / Colors",
        "Planned Sizes",
        "Target ASP (₹)",
        "Target Deal (₹)",
        "Pipeline Stage",
        "Comments / Notes"
    ]
    ws_pipe.append(headers_pipe)
    ws_pipe.row_dimensions[1].height = 36

    for col_idx in range(1, len(headers_pipe) + 1):
        cell = ws_pipe.cell(row=1, column=col_idx)
        cell.font = font_header
        cell.alignment = align_center
        cell.border = crisp_border
        h_name = headers_pipe[col_idx - 1]
        if "Status" in h_name or "Stage" in h_name:
            cell.fill = fill_header_purple
        elif "Target" in h_name:
            cell.fill = fill_header_bronze
        elif "Sizes" in h_name:
            cell.fill = fill_header_teal
        else:
            cell.fill = fill_header_navy

    pipeline_data = database.get_future_pipeline_skus()
    fill_purple_badge = PatternFill(start_color="EEF2FF", end_color="EEF2FF", fill_type="solid")
    font_purple_badge = Font(name="Calibri", size=10, bold=True, color="3730A3")

    for r_idx, item in enumerate(pipeline_data, start=2):
        ws_pipe.row_dimensions[r_idx].height = 24
        asp_val = f"₹{item['asp']:.0f}" if item["asp"] > 0 else "-"
        deal_val = f"₹{item['deal_price']:.0f}" if item["deal_price"] > 0 else "-"

        row_vals = [
            item["master_sku"],
            item["style_code"],
            item["status"],
            item["colors_summary"],
            item["sizes"],
            asp_val,
            deal_val,
            item["stage"],
            item.get("notes", "")
        ]
        ws_pipe.append(row_vals)

        for c_idx in range(1, len(row_vals) + 1):
            cell = ws_pipe.cell(row=r_idx, column=c_idx)
            cell.font = font_regular
            cell.border = crisp_border
            if c_idx in (4, 9):
                cell.alignment = align_left
            else:
                cell.alignment = align_center

        # Format Master SKU
        ws_pipe.cell(row=r_idx, column=1).font = font_bold

        # Format Catalog Status badge
        c_status = ws_pipe.cell(row=r_idx, column=3)
        if item["status"] == "Active on Amazon":
            c_status.fill = fill_green
            c_status.font = font_green
        else:
            c_status.fill = fill_purple_badge
            c_status.font = font_purple_badge

    pipe_widths = {
        "A": 16, # Master SKU
        "B": 14, # Style Code
        "C": 26, # Catalog Status
        "D": 38, # Active Variations / Colors
        "E": 20, # Planned Sizes
        "F": 20, # Target ASP (₹)
        "G": 20, # Target Deal (₹)
        "H": 26, # Pipeline Stage
        "I": 32  # Comments / Notes
    }
    for col_letter, width in pipe_widths.items():
        ws_pipe.column_dimensions[col_letter].width = width
    ws_pipe.freeze_panes = "A2"

    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return output_path

def generate_catalog_template_excel(output_path: str = None) -> str:
    """
    Generates an editable master catalog template Excel sheet pre-populated with
    all current listings from the database. Users can edit prices/details, add new rows,
    or delete rows, then upload it back.
    """
    if not output_path:
        output_path = str(config.BASE_DIR / "clothing_master_catalog_template.xlsx")

    wb = openpyxl.Workbook()
    wb.remove(wb.active) # Remove default blank sheet

    # Fonts & Styles
    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_regular = Font(name="Calibri", size=10)
    font_bold = Font(name="Calibri", size=10, bold=True)
    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")

    crisp_border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1")
    )

    fill_navy = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    fill_bronze = PatternFill(start_color="B97034", end_color="B97034", fill_type="solid")
    fill_teal = PatternFill(start_color="0F766E", end_color="0F766E", fill_type="solid")
    fill_slate = PatternFill(start_color="475569", end_color="475569", fill_type="solid")

    # SHEET 1: Catalog_Data
    ws = wb.create_sheet(title="Catalog_Data")
    headers = [
        "seller-sku",
        "asin1",
        "item-name",
        "Style",
        "Size",
        "Parent SKU",
        "ASP",
        "deal price",
        "Cost",
        "Cost Sheet Match",
        "listing-id"
    ]
    ws.append(headers)
    ws.row_dimensions[1].height = 30

    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = font_header
        cell.alignment = align_center
        cell.border = crisp_border
        if h in ("ASP", "deal price"):
            cell.fill = fill_bronze
        elif h in ("Cost", "Cost Sheet Match"):
            cell.fill = fill_teal
        elif h == "listing-id":
            cell.fill = fill_slate
        else:
            cell.fill = fill_navy

    # Load all current listings
    with database.get_connection() as conn:
        rows = conn.execute("""
            SELECT seller_sku, asin, title, style, size, parent_sku, asp, deal_price, cost, cost_sheet_match, listing_id
            FROM listings
            ORDER BY parent_sku ASC, size ASC, seller_sku ASC
        """).fetchall()

    for r_idx, r in enumerate(rows, start=2):
        ws.row_dimensions[r_idx].height = 20
        row_vals = [
            r["seller_sku"],
            r["asin"],
            r["title"] or "",
            r["style"] or "",
            r["size"] or "",
            r["parent_sku"] or "",
            r["asp"] or 0,
            r["deal_price"] or 0,
            r["cost"] or 0,
            r["cost_sheet_match"] or "",
            r["listing_id"] or ""
        ]
        ws.append(row_vals)

        for c_idx in range(1, len(row_vals) + 1):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.font = font_regular
            cell.border = crisp_border
            if c_idx in (1, 2, 4, 5, 6, 7, 8, 9, 11):
                cell.alignment = align_center
            else:
                cell.alignment = align_left

    ws.freeze_panes = "A2"
    for col in ws.columns:
        max_len = max(len(str(cell.value or "")) for cell in col)
        col_letter = get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 50)

    # SHEET 2: Instructions & Guide
    ws_guide = wb.create_sheet(title="Instructions & Guide")
    ws_guide.row_dimensions[1].height = 28

    guide_title = ws_guide.cell(row=1, column=1, value="Apparel Master Catalog Template - Usage Instructions")
    guide_title.font = Font(name="Calibri", size=14, bold=True, color="1E293B")

    instructions = [
        "",
        "HOW TO USE THIS MASTER TEMPLATE:",
        "1. EDIT EXISTING ITEMS:",
        "   - You can update ASP, Deal Price, Cost, Title, or Style directly on the 'Catalog_Data' sheet.",
        "   - Keep 'seller-sku' and 'asin1' matching your Amazon inventory.",
        "",
        "2. ADD NEW ITEMS / SKUS:",
        "   - Simply scroll to the bottom of the 'Catalog_Data' sheet and add new rows.",
        "   - Required columns for new items: 'seller-sku', 'asin1', 'item-name', 'ASP'.",
        "   - You can leave 'listing-id' blank for new items (the system generates it automatically).",
        "   - Sizes (XS, S, M, L, XL, etc.) and Parent SKU are auto-detected from your SKU name (e.g. DEMO-TEE-101_L).",
        "",
        "3. REMOVE ITEMS (DISCONTINUED SKUS):",
        "   - Delete the entire row for any SKU you no longer want to track.",
        "   - When uploading, choose 'Full Sync / Replace' mode in the dashboard to remove deleted items from the database.",
        "",
        "4. UPLOAD BACK TO SENTINEL:",
        "   - Save this file (.xlsx) to your computer.",
        "   - Open the Clothing Mapping Dashboard (http://localhost:8000), click 'Upload Report', select this file, and click 'Upload & Sync'.",
        "   - All changes take effect immediately and will be checked on the next sweep."
    ]

    for idx, text in enumerate(instructions, start=2):
        cell = ws_guide.cell(row=idx, column=1, value=text)
        if text.startswith("HOW TO") or text.startswith("1.") or text.startswith("2.") or text.startswith("3.") or text.startswith("4."):
            cell.font = Font(name="Calibri", size=11, bold=True, color="1E293B")
        else:
            cell.font = Font(name="Calibri", size=10, color="475569")

    ws_guide.column_dimensions["A"].width = 110

    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return output_path
