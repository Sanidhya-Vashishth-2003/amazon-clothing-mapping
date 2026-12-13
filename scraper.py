import re
import time
import random
import logging
from typing import Dict, Any, Optional
from bs4 import BeautifulSoup
import requests
from requests.adapters import HTTPAdapter

import config

logger = logging.getLogger("amazon_scraper")

# Thread-safe persistent session with connection pooling
session = requests.Session()
adapter = HTTPAdapter(pool_connections=35, pool_maxsize=35, max_retries=1)
session.mount("https://", adapter)
session.mount("http://", adapter)

USER_AGENTS = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/128.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/127.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:130.0) Gecko/20100101 Firefox/130.0",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/128.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/129.0.0.0 Safari/537.36 Edg/129.0.0.0",
]

def generate_amazon_cookies() -> Dict[str, str]:
    return {
        "session-id": f"2{random.randint(50, 65)}-{random.randint(1000000, 9999999)}-{random.randint(1000000, 9999999)}",
        "ubid-acbin": f"2{random.randint(50, 65)}-{random.randint(1000000, 9999999)}-{random.randint(1000000, 9999999)}",
        "i18n-prefs": "INR",
        "lc-acbin": "en_IN",
    }

def clean_price_string(price_str: str) -> Optional[float]:
    if not price_str:
        return None
    clean = re.sub(r"[^\d.]", "", price_str)
    try:
        val = float(clean)
        return val if val > 0 else None
    except ValueError:
        return None

def fetch_asin_page(asin: str, max_retries: int = 3) -> Dict[str, Any]:
    urls = [
        f"https://www.amazon.in/dp/{asin}",
        f"https://www.amazon.in/gp/product/{asin}"
    ]
    
    for attempt in range(max_retries + 1):
        url = urls[attempt % len(urls)]
        headers = {
            "User-Agent": random.choice(USER_AGENTS),
            "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,image/apng,*/*;q=0.8",
            "Accept-Language": "en-IN,en-GB;q=0.9,en-US;q=0.8,en;q=0.7",
            "Accept-Encoding": "gzip, deflate, br",
            "Sec-Fetch-Dest": "document",
            "Sec-Fetch-Mode": "navigate",
            "Sec-Fetch-Site": "none",
            "Sec-Fetch-User": "?1",
            "Upgrade-Insecure-Requests": "1",
        }
        cookies = generate_amazon_cookies()

        try:
            resp = session.get(url, headers=headers, cookies=cookies, timeout=12)
            if resp.status_code == 404:
                return {"success": True, "status_code": 404, "html": "", "url": url}
            elif resp.status_code in (503, 429):
                time.sleep(1.5 * (attempt + 1) + random.uniform(0.5, 1.2))
                continue
            
            html = resp.text
            if "api-services-support@amazon.com" in html or "Enter the characters you see below" in html:
                time.sleep(2.0 * (attempt + 1) + random.uniform(0.5, 1.5))
                continue

            return {"success": True, "status_code": resp.status_code, "html": html, "url": url}
        except Exception:
            time.sleep(1.0 * (attempt + 1))

    return {"success": False, "status_code": 500, "html": "", "url": urls[0]}

def parse_amazon_page(asin: str, html: str, status_code: int, target_asp: float, target_deal_price: float) -> Dict[str, Any]:
    if status_code == 404 or "Looking for something? We're sorry" in html or "Page Not Found" in html:
        return {
            "asin": asin,
            "title": "Page Not Found",
            "live_price": None,
            "price_status": "NO_PRICE",
            "stock_status": "NOT_FOUND",
            "buybox_seller": "None",
            "mapping_status": "NO_BUYBOX",
            "raw_html_found": False
        }

    soup = BeautifulSoup(html, "html.parser")

    # Title extraction
    title = "Unknown Title"
    title_elem = soup.select_one("#productTitle")
    if title_elem:
        title = title_elem.get_text(strip=True)
    else:
        title_tag = soup.find("title")
        if title_tag:
            title = title_tag.get_text(strip=True).split(":")[0].strip()

    # Stock availability check
    avail_elem = soup.select_one("#availability")
    avail_text = avail_elem.get_text(strip=True) if avail_elem else ""

    stock_status = "LIVE"
    if "currently unavailable" in avail_text.lower():
        stock_status = "OUT_OF_STOCK"
    elif "temporarily out of stock" in avail_text.lower():
        stock_status = "OUT_OF_STOCK"

    # Price extraction - strictly targeted to actual selling price
    live_price: Optional[float] = None

    targeted_price_selectors = [
        ".apex-pricetopay-value:not(.a-text-price) .a-offscreen",
        ".reinventPricePriceToPayMargin:not(.a-text-price) .a-offscreen",
        ".priceToPay:not(.a-text-price) .a-offscreen",
        "#corePriceDisplay_desktop_feature_div .priceToPay .a-offscreen",
        "#apex_desktop .apex-pricetopay-value .a-offscreen",
        "#corePrice_desktop .priceToPay .a-offscreen",
        "#priceblock_dealprice",
        "#priceblock_ourprice",
        "#tabular-buybox .a-price:not(.a-text-price) .a-offscreen",
    ]

    for sel in targeted_price_selectors:
        found = soup.select(sel)
        for elem in found:
            parent = elem.find_parent(class_=re.compile(r"basisPrice|a-text-price|apex-basisprice-value"))
            if parent:
                continue
            candidate = clean_price_string(elem.get_text(strip=True))
            if candidate and candidate > 1:
                live_price = candidate
                break
        if live_price is not None:
            break

    if live_price is None:
        core_block = soup.select_one("#apex_desktop") or soup.select_one("#corePriceDisplay_desktop_feature_div")
        if core_block:
            for p in core_block.select(".a-price:not(.a-text-price):not(.apex-basisprice-value)"):
                off = p.select_one(".a-offscreen")
                if off:
                    candidate = clean_price_string(off.get_text(strip=True))
                    if candidate and candidate > 1:
                        live_price = candidate
                        break

    # Price comparison logic
    tol = config.PRICE_TOLERANCE
    if stock_status == "OUT_OF_STOCK" and live_price is None:
        price_status = "OUT_OF_STOCK"
    elif live_price is None:
        price_status = "NO_PRICE"
    else:
        if target_asp > 0 and live_price > (target_asp + tol):
            price_status = "SELLING_ABOVE_ASP"
        elif target_deal_price > 0 and live_price < (target_deal_price - tol):
            price_status = "BELOW_DEAL"
        elif target_deal_price > 0 and abs(live_price - target_deal_price) <= tol:
            price_status = "MATCH_DEAL"
        elif target_asp > 0 and abs(live_price - target_asp) <= tol:
            price_status = "MATCH_ASP"
        else:
            price_status = "PRICE_MISMATCH"

    # Seller & Buybox mapping check
    buybox_seller = "Unknown"
    auth_seller = config.AUTHORIZED_SELLER.lower()
    comp_seller = config.COMPANY_SELLER.lower()

    # 1. sellerProfileTriggerId
    seller_elem = soup.select_one("#sellerProfileTriggerId")
    if seller_elem:
        buybox_seller = seller_elem.get_text(strip=True)
    else:
        # 2. Tabular buybox: Sold by
        tabular_match = re.search(r"Sold by\s*</span>\s*</div>\s*<div[^>]*>\s*<span[^>]*>([^<]+)</span>", html, re.IGNORECASE)
        if tabular_match:
            buybox_seller = tabular_match.group(1).strip()
        else:
            # 3. Merchant info
            merchant_elem = soup.select_one("#merchant-info")
            if merchant_elem:
                m_text = merchant_elem.get_text(" ", strip=True)
                sold_by_match = re.search(r"Sold by\s+([^,]+?)(?:\s+and\s+Fulfilled|\.|$)", m_text, re.IGNORECASE)
                if sold_by_match:
                    buybox_seller = sold_by_match.group(1).strip()
                elif auth_seller and auth_seller in m_text.lower():
                    buybox_seller = config.AUTHORIZED_SELLER
                elif comp_seller and comp_seller in m_text.lower():
                    buybox_seller = config.COMPANY_SELLER
                else:
                    buybox_seller = m_text[:40]

    # Fallback if still unknown
    if buybox_seller == "Unknown":
        if config.AUTHORIZED_SELLER and config.AUTHORIZED_SELLER in html:
            buybox_seller = config.AUTHORIZED_SELLER
        elif config.COMPANY_SELLER and config.COMPANY_SELLER in html:
            buybox_seller = config.COMPANY_SELLER

    # Determine mapping status
    seller_lower = buybox_seller.lower().strip()
    if stock_status == "OUT_OF_STOCK" and (seller_lower in ("unknown", "none", "") or not buybox_seller):
        mapping_status = "NO_BUYBOX"
    elif auth_seller in seller_lower:
        mapping_status = "AUTHORIZED"
    elif comp_seller in seller_lower:
        mapping_status = "COMPANY_SELLER"
    elif seller_lower not in ("unknown", "none", ""):
        mapping_status = "MAPPED_BY_OTHER"
    else:
        if "Available from these sellers" in html or "See All Buying Options" in html:
            mapping_status = "NO_BUYBOX"
        else:
            mapping_status = "UNKNOWN"

    # Star Rating and Review Count extraction (scoped strictly to product review container)
    rating: Optional[float] = None
    review_count: Optional[int] = None

    # Review container: On Amazon product pages, the genuine review and rating belong strictly inside
    # #averageCustomerReviews or div[data-feature-name="averageCustomerReviews"].
    # Never query global page spans or regex, which picks up sponsored products & recommendation carousels!
    rev_container = soup.select_one('#averageCustomerReviews, div[data-feature-name="averageCustomerReviews"]')
    if rev_container:
        # 1. Review Count (e.g. 34 ratings, 34 reviews, (34))
        rev_elem = rev_container.select_one('#acrCustomerReviewText')
        if rev_elem:
            m_c = re.search(r'([\d,]+)', rev_elem.get_text(strip=True))
            if m_c:
                clean = m_c.group(1).replace(',', '')
                if clean.isdigit():
                    review_count = int(clean)

        # 2. Star Rating (e.g. <span class="a-size-small a-color-base"> 3.6 </span> or #acrPopover span.a-icon-alt)
        r_elem = rev_container.select_one('span.a-size-small.a-color-base, #acrPopover span.a-icon-alt, i.a-icon-star span.a-icon-alt, i.a-icon-star-mini span.a-icon-alt')
        if r_elem:
            m_r = re.search(r'(\d+(?:\.\d+)?)', r_elem.get_text(strip=True))
            if m_r:
                try:
                    val = float(m_r.group(1))
                    if 0.5 <= val <= 5.0:
                        rating = val
                except ValueError:
                    pass

        if rating is None:
            popover = rev_container.select_one('#acrPopover')
            if popover and popover.get('title'):
                m_r = re.search(r'(\d+(?:\.\d+)?)', popover['title'])
                if m_r:
                    try:
                        val = float(m_r.group(1))
                        if 0.5 <= val <= 5.0:
                            rating = val
                    except ValueError:
                        pass

    # Safety check: If a product has no reviews or 0 reviews, or no rating,
    # it must NOT show any rating. Both must be valid (> 0).
    if not review_count or review_count <= 0 or not rating or rating <= 0:
        rating = 0.0
        review_count = 0

    return {
        "asin": asin,
        "title": title[:150],
        "live_price": live_price,
        "price_status": price_status,
        "stock_status": stock_status,
        "buybox_seller": buybox_seller,
        "mapping_status": mapping_status,
        "rating": rating or 0.0,
        "review_count": review_count or 0,
        "raw_html_found": True
    }

def check_asin(asin: str, target_asp: float, target_deal_price: float) -> Dict[str, Any]:
    res = fetch_asin_page(asin)
    if not res["success"] and res["status_code"] != 404:
        return {
            "asin": asin,
            "title": None,
            "live_price": None,
            "price_status": "FETCH_RETRY",
            "stock_status": "FETCH_RETRY",
            "buybox_seller": "Unknown",
            "mapping_status": "NO_BUYBOX",
            "is_error": True,
            "raw_html_found": False
        }
    
    return parse_amazon_page(asin, res["html"], res["status_code"], target_asp, target_deal_price)
