import os
import json
import logging
from typing import List, Dict, Any, Optional
from collections import defaultdict
import gspread
from google.oauth2.service_account import Credentials

import config
import database
import auto_fixer

logger = logging.getLogger("google_sheets")

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive"
]

DASHBOARD_COL_WIDTHS = [
    (0, 1, 240),   # Comment
    (1, 2, 120),   # Master SKU
    (2, 3, 180),   # Color / Fabric Code
    (3, 4, 120),   # Live Status
    (4, 5, 180),   # Buy Box Winner
    (5, 6, 140),   # Rating & Reviews
    (6, 7, 130),   # Target ASP (₹)
    (7, 8, 130),   # Target Deal (₹)
    (8, 9, 150),   # Deal Status
    (9, 10, 115),  # XS (Live Price)
    (10, 11, 115), # S (Live Price)
    (11, 12, 115), # M (Live Price)
    (12, 13, 115), # L (Live Price)
    (13, 14, 115), # XL (Live Price)
    (14, 15, 170), # Status
    (15, 16, 180), # Last Update Time & Date
    (16, 17, 260), # Amazon Link
]

PIPELINE_COL_WIDTHS = [
    (0, 1, 130),   # Master SKU
    (1, 2, 110),   # Style Code
    (2, 3, 200),   # Catalog Status
    (3, 4, 320),   # Active Variations / Colors
    (4, 5, 160),   # Planned Sizes
    (5, 6, 150),   # Target ASP (₹)
    (6, 7, 150),   # Target Deal (₹)
    (7, 8, 200),   # Pipeline Stage
    (8, 9, 240),   # Comments / Notes
]

SKU_COL_WIDTHS = [
    (0, 1, 180),   # Seller SKU
    (1, 2, 70),    # Size
    (2, 3, 160),   # Parent Style SKU
    (3, 4, 130),   # ASIN
    (4, 5, 380),   # Product Title
    (5, 6, 120),   # Stock Status
    (6, 7, 180),   # Buybox Winner
    (7, 8, 150),   # Deal (Active / Inactive)
    (8, 9, 120),   # Target ASP (₹)
    (9, 10, 120),  # Target Deal (₹)
    (10, 11, 140), # Mismatch in Deal
    (11, 12, 150), # Live Selling Price (₹)
    (12, 13, 140), # Price Status
    (13, 14, 380), # Style All-Sizes Stock Status
    (14, 15, 160), # Duplicate Listing?
    (15, 16, 320), # Issue Summary
    (16, 17, 160), # Last Checked At
    (17, 18, 220), # Amazon Link
]

MATRIX_COL_WIDTHS = [
    (0, 1, 160),   # Parent Style SKU
    (1, 2, 110),   # Style Code
    (2, 3, 180),   # Color / Match
    (3, 4, 380),   # Product Title
    (4, 5, 120),   # Target ASP
    (5, 6, 120),   # Target Deal
    (6, 7, 180),   # Stock Summary
    (7, 8, 120),   # OOS Sizes
    (8, 9, 130),   # XS
    (9, 10, 130),  # S
    (10, 11, 130), # M
    (11, 12, 130), # L
    (12, 13, 130), # XL
    (13, 14, 180), # Buybox Winner(s)
    (14, 15, 150), # Selling > ASP?
    (15, 16, 180), # Health Status
]

LOG_COL_WIDTHS = [
    (0, 1, 80),    # Log ID
    (1, 2, 160),   # Date & Time
    (2, 3, 160),   # Seller SKU
    (3, 4, 70),    # Size
    (4, 5, 140),   # Style
    (5, 6, 130),   # ASIN
    (6, 7, 160),   # Event Type
    (7, 8, 130),   # Previous Value
    (8, 9, 130),   # New Value
    (9, 10, 110),  # Severity
    (10, 11, 350), # Details
]

def get_service_account_email() -> str:
    """Returns the client email from the configured service account JSON."""
    try:
        json_path = os.getenv("GOOGLE_SERVICE_ACCOUNT_FILE", str(config.BASE_DIR / "service_account.json"))
        json_env = os.getenv("GOOGLE_SERVICE_ACCOUNT_JSON", "")
        if json_env.strip():
            return json.loads(json_env).get("client_email", "")
        elif os.path.exists(json_path):
            with open(json_path, "r", encoding="utf-8") as f:
                return json.load(f).get("client_email", "")
    except Exception:
        pass
    return ""

def get_gspread_client() -> Optional[gspread.Client]:
    """Authenticates with Google Sheets API via Service Account."""
    json_path = os.getenv("GOOGLE_SERVICE_ACCOUNT_FILE", str(config.BASE_DIR / "service_account.json"))
    json_env = os.getenv("GOOGLE_SERVICE_ACCOUNT_JSON", "")

    try:
        if json_env.strip():
            info = json.loads(json_env)
            creds = Credentials.from_service_account_info(info, scopes=SCOPES)
            return gspread.authorize(creds)
        elif os.path.exists(json_path):
            creds = Credentials.from_service_account_file(json_path, scopes=SCOPES)
            return gspread.authorize(creds)
        else:
            logger.warning(f"Service account file not found at {json_path}")
            return None
    except Exception as e:
        logger.error(f"Google Sheets authentication error: {e}")
        return None

def format_dashboard_worksheet(spreadsheet: gspread.Spreadsheet, ws: gspread.Worksheet, row_count: int):
    sheet_id = ws.id
    requests = []

    # Clean existing conditional format rules
    try:
        meta = spreadsheet.fetch_sheet_metadata()
        for s in meta.get("sheets", []):
            if s.get("properties", {}).get("sheetId") == sheet_id:
                for i in range(len(s.get("conditionalFormats", [])) - 1, -1, -1):
                    requests.append({"deleteConditionalFormatRule": {"sheetId": sheet_id, "index": i}})
    except Exception:
        pass

    # Freeze row 1
    requests.append({
        "updateSheetProperties": {
            "properties": {"sheetId": sheet_id, "gridProperties": {"frozenRowCount": 1}},
            "fields": "gridProperties.frozenRowCount"
        }
    })

    # Clear formatting & values on any leftover rows beyond row_count
    requests.append({
        "updateCells": {
            "range": {
                "sheetId": sheet_id,
                "startRowIndex": row_count,
                "endRowIndex": max(row_count + 100, 200),
                "startColumnIndex": 0,
                "endColumnIndex": 26
            },
            "fields": "userEnteredFormat,userEnteredValue"
        }
    })

    # Column widths
    for s_col, e_col, w in DASHBOARD_COL_WIDTHS:
        requests.append({
            "updateDimensionProperties": {
                "range": {"sheetId": sheet_id, "dimension": "COLUMNS", "startIndex": s_col, "endIndex": e_col},
                "properties": {"pixelSize": w},
                "fields": "pixelSize"
            }
        })

    # Header & Data Heights
    requests.append({
        "updateDimensionProperties": {
            "range": {"sheetId": sheet_id, "dimension": "ROWS", "startIndex": 0, "endIndex": 1},
            "properties": {"pixelSize": 54},
            "fields": "pixelSize"
        }
    })
    requests.append({
        "updateDimensionProperties": {
            "range": {"sheetId": sheet_id, "dimension": "ROWS", "startIndex": 1, "endIndex": row_count},
            "properties": {"pixelSize": 32},
            "fields": "pixelSize"
        }
    })

    # Header Fills: Navy for Info (0-5), Bronze for Rating & Target ASP & Deal (5-8), Purple for Deal Status (8-9), Teal for Sizes & Status (9-15), Navy for Rest (15-17)
    requests.append({
        "repeatCell": {
            "range": {"sheetId": sheet_id, "startRowIndex": 0, "endRowIndex": 1, "startColumnIndex": 0, "endColumnIndex": 5},
            "cell": {
                "userEnteredFormat": {
                    "backgroundColor": {"red": 0.118, "green": 0.161, "blue": 0.231},
                    "textFormat": {"bold": True, "foregroundColor": {"red": 1.0, "green": 1.0, "blue": 1.0}, "fontSize": 11},
                    "horizontalAlignment": "CENTER", "verticalAlignment": "MIDDLE", "wrapStrategy": "WRAP"
                }
            },
            "fields": "userEnteredFormat(backgroundColor,textFormat,horizontalAlignment,verticalAlignment,wrapStrategy)"
        }
    })
    requests.append({
        "repeatCell": {
            "range": {"sheetId": sheet_id, "startRowIndex": 0, "endRowIndex": 1, "startColumnIndex": 5, "endColumnIndex": 8},
            "cell": {
                "userEnteredFormat": {
                    "backgroundColor": {"red": 0.725, "green": 0.439, "blue": 0.204}, # Warm Bronze
                    "textFormat": {"bold": True, "foregroundColor": {"red": 1.0, "green": 1.0, "blue": 1.0}, "fontSize": 11},
                    "horizontalAlignment": "CENTER", "verticalAlignment": "MIDDLE", "wrapStrategy": "WRAP"
                }
            },
            "fields": "userEnteredFormat(backgroundColor,textFormat,horizontalAlignment,verticalAlignment,wrapStrategy)"
        }
    })
    requests.append({
        "repeatCell": {
            "range": {"sheetId": sheet_id, "startRowIndex": 0, "endRowIndex": 1, "startColumnIndex": 8, "endColumnIndex": 9},
            "cell": {
                "userEnteredFormat": {
                    "backgroundColor": {"red": 0.263, "green": 0.220, "blue": 0.792}, # Indigo / Purple
                    "textFormat": {"bold": True, "foregroundColor": {"red": 1.0, "green": 1.0, "blue": 1.0}, "fontSize": 11},
                    "horizontalAlignment": "CENTER", "verticalAlignment": "MIDDLE", "wrapStrategy": "WRAP"
                }
            },
            "fields": "userEnteredFormat(backgroundColor,textFormat,horizontalAlignment,verticalAlignment,wrapStrategy)"
        }
    })
    requests.append({
        "repeatCell": {
            "range": {"sheetId": sheet_id, "startRowIndex": 0, "endRowIndex": 1, "startColumnIndex": 9, "endColumnIndex": 15},
            "cell": {
                "userEnteredFormat": {
                    "backgroundColor": {"red": 0.059, "green": 0.463, "blue": 0.431}, # Dark Teal
                    "textFormat": {"bold": True, "foregroundColor": {"red": 1.0, "green": 1.0, "blue": 1.0}, "fontSize": 11},
                    "horizontalAlignment": "CENTER", "verticalAlignment": "MIDDLE", "wrapStrategy": "WRAP"
                }
            },
            "fields": "userEnteredFormat(backgroundColor,textFormat,horizontalAlignment,verticalAlignment,wrapStrategy)"
        }
    })
    requests.append({
        "repeatCell": {
            "range": {"sheetId": sheet_id, "startRowIndex": 0, "endRowIndex": 1, "startColumnIndex": 15, "endColumnIndex": 17},
            "cell": {
                "userEnteredFormat": {
                    "backgroundColor": {"red": 0.118, "green": 0.161, "blue": 0.231},
                    "textFormat": {"bold": True, "foregroundColor": {"red": 1.0, "green": 1.0, "blue": 1.0}, "fontSize": 11},
                    "horizontalAlignment": "CENTER", "verticalAlignment": "MIDDLE", "wrapStrategy": "WRAP"
                }
            },
            "fields": "userEnteredFormat(backgroundColor,textFormat,horizontalAlignment,verticalAlignment,wrapStrategy)"
        }
    })

    # Default Center alignment for data rows
    requests.append({
        "repeatCell": {
            "range": {"sheetId": sheet_id, "startRowIndex": 1, "endRowIndex": row_count, "startColumnIndex": 0, "endColumnIndex": 17},
            "cell": {
                "userEnteredFormat": {
                    "horizontalAlignment": "CENTER", "verticalAlignment": "MIDDLE", "wrapStrategy": "CLIP",
                    "textFormat": {"fontSize": 10}
                }
            },
            "fields": "userEnteredFormat(horizontalAlignment,verticalAlignment,wrapStrategy,textFormat.fontSize)"
        }
    })

    # Left-align ONLY Comment (Col 0) for note readability; all other columns (1 to 16) are centered
    requests.append({
        "repeatCell": {
            "range": {"sheetId": sheet_id, "startRowIndex": 1, "endRowIndex": row_count, "startColumnIndex": 0, "endColumnIndex": 1},
            "cell": {"userEnteredFormat": {"horizontalAlignment": "LEFT", "verticalAlignment": "MIDDLE"}},
            "fields": "userEnteredFormat(horizontalAlignment,verticalAlignment)"
        }
    })

    # Borders across all data rows
    requests.append({
        "updateBorders": {
            "range": {"sheetId": sheet_id, "startRowIndex": 0, "endRowIndex": row_count, "startColumnIndex": 0, "endColumnIndex": 17},
            "top": {"style": "SOLID", "color": {"red": 0.58, "green": 0.64, "blue": 0.72}},
            "bottom": {"style": "SOLID", "color": {"red": 0.58, "green": 0.64, "blue": 0.72}},
            "left": {"style": "SOLID", "color": {"red": 0.58, "green": 0.64, "blue": 0.72}},
            "right": {"style": "SOLID", "color": {"red": 0.58, "green": 0.64, "blue": 0.72}},
            "innerHorizontal": {"style": "SOLID", "color": {"red": 0.70, "green": 0.75, "blue": 0.82}},
            "innerVertical": {"style": "SOLID", "color": {"red": 0.70, "green": 0.75, "blue": 0.82}}
        }
    })

    # Conditional formatting:
    # 1. Live Status (Col D = index 3) Live -> Green
    requests.append({
        "addConditionalFormatRule": {
            "rule": {
                "ranges": [{"sheetId": sheet_id, "startRowIndex": 1, "endRowIndex": row_count, "startColumnIndex": 3, "endColumnIndex": 4}],
                "booleanRule": {
                    "condition": {"type": "TEXT_EQ", "values": [{"userEnteredValue": "Live"}]},
                    "format": {
                        "backgroundColor": {"red": 0.525, "green": 0.937, "blue": 0.675},
                        "textFormat": {"bold": True, "foregroundColor": {"red": 0.078, "green": 0.325, "blue": 0.176}}
                    }
                }
            },
            "index": 0
        }
    })
    # 2. Live Status (Col D = index 3) Not Live -> Red
    requests.append({
        "addConditionalFormatRule": {
            "rule": {
                "ranges": [{"sheetId": sheet_id, "startRowIndex": 1, "endRowIndex": row_count, "startColumnIndex": 3, "endColumnIndex": 4}],
                "booleanRule": {
                    "condition": {"type": "TEXT_EQ", "values": [{"userEnteredValue": "Not Live"}]},
                    "format": {
                        "backgroundColor": {"red": 0.996, "green": 0.886, "blue": 0.886},
                        "textFormat": {"bold": True, "foregroundColor": {"red": 0.600, "green": 0.106, "blue": 0.106}}
                    }
                }
            },
            "index": 1
        }
    })
    # 3. Buy Box Winner (Col E = index 4) Authorized Seller -> Green
    requests.append({
        "addConditionalFormatRule": {
            "rule": {
                "ranges": [{"sheetId": sheet_id, "startRowIndex": 1, "endRowIndex": row_count, "startColumnIndex": 4, "endColumnIndex": 5}],
                "booleanRule": {
                    "condition": {"type": "TEXT_CONTAINS", "values": [{"userEnteredValue": config.AUTHORIZED_SELLER}]},
                    "format": {
                        "backgroundColor": {"red": 0.525, "green": 0.937, "blue": 0.675},
                        "textFormat": {"bold": True, "foregroundColor": {"red": 0.078, "green": 0.325, "blue": 0.176}}
                    }
                }
            },
            "index": 2
        }
    })
    # 4. Buy Box Winner (Col E = index 4) Secondary Seller -> Orange
    requests.append({
        "addConditionalFormatRule": {
            "rule": {
                "ranges": [{"sheetId": sheet_id, "startRowIndex": 1, "endRowIndex": row_count, "startColumnIndex": 4, "endColumnIndex": 5}],
                "booleanRule": {
                    "condition": {"type": "TEXT_CONTAINS", "values": [{"userEnteredValue": config.COMPANY_SELLER}]},
                    "format": {
                        "backgroundColor": {"red": 1.0, "green": 0.929, "blue": 0.835},
                        "textFormat": {"bold": True, "foregroundColor": {"red": 0.604, "green": 0.204, "blue": 0.071}}
                    }
                }
            },
            "index": 3
        }
    })
    # 5. Price Status (Col I = index 8) Equal Deal -> Green
    requests.append({
        "addConditionalFormatRule": {
            "rule": {
                "ranges": [{"sheetId": sheet_id, "startRowIndex": 1, "endRowIndex": row_count, "startColumnIndex": 8, "endColumnIndex": 9}],
                "booleanRule": {
                    "condition": {"type": "TEXT_CONTAINS", "values": [{"userEnteredValue": "Deal"}]},
                    "format": {
                        "backgroundColor": {"red": 0.525, "green": 0.937, "blue": 0.675},
                        "textFormat": {"bold": True, "foregroundColor": {"red": 0.078, "green": 0.325, "blue": 0.176}}
                    }
                }
            },
            "index": 4
        }
    })
    # 6. Price Status (Col I = index 8) Equal ASP -> Aesthetic Orange
    requests.append({
        "addConditionalFormatRule": {
            "rule": {
                "ranges": [{"sheetId": sheet_id, "startRowIndex": 1, "endRowIndex": row_count, "startColumnIndex": 8, "endColumnIndex": 9}],
                "booleanRule": {
                    "condition": {"type": "TEXT_CONTAINS", "values": [{"userEnteredValue": "ASP"}]},
                    "format": {
                        "backgroundColor": {"red": 1.0, "green": 0.929, "blue": 0.835},
                        "textFormat": {"bold": True, "foregroundColor": {"red": 0.604, "green": 0.204, "blue": 0.071}}
                    }
                }
            },
            "index": 5
        }
    })
    # 7. Price Status (Col I = index 8) Mismatch / OOS -> Red
    requests.append({
        "addConditionalFormatRule": {
            "rule": {
                "ranges": [{"sheetId": sheet_id, "startRowIndex": 1, "endRowIndex": row_count, "startColumnIndex": 8, "endColumnIndex": 9}],
                "booleanRule": {
                    "condition": {"type": "TEXT_CONTAINS", "values": [{"userEnteredValue": "Mismatch"}]},
                    "format": {
                        "backgroundColor": {"red": 0.996, "green": 0.886, "blue": 0.886},
                        "textFormat": {"bold": True, "foregroundColor": {"red": 0.600, "green": 0.106, "blue": 0.106}}
                    }
                }
            },
            "index": 6
        }
    })
    # 8. Sizes (Cols 9 to 14: XS to XL) OOS -> Red
    requests.append({
        "addConditionalFormatRule": {
            "rule": {
                "ranges": [{"sheetId": sheet_id, "startRowIndex": 1, "endRowIndex": row_count, "startColumnIndex": 9, "endColumnIndex": 14}],
                "booleanRule": {
                    "condition": {"type": "CUSTOM_FORMULA", "values": [{"userEnteredValue": '=ISNUMBER(SEARCH("OOS", J2))'}]},
                    "format": {
                        "backgroundColor": {"red": 0.996, "green": 0.886, "blue": 0.886},
                        "textFormat": {"bold": True, "foregroundColor": {"red": 0.600, "green": 0.106, "blue": 0.106}}
                    }
                }
            },
            "index": 7
        }
    })
    # 9. Sizes (Cols 9 to 14: XS to XL) Live price (₹) -> Soft Green
    requests.append({
        "addConditionalFormatRule": {
            "rule": {
                "ranges": [{"sheetId": sheet_id, "startRowIndex": 1, "endRowIndex": row_count, "startColumnIndex": 9, "endColumnIndex": 14}],
                "booleanRule": {
                    "condition": {"type": "CUSTOM_FORMULA", "values": [{"userEnteredValue": '=AND(ISNUMBER(SEARCH("₹", J2)), NOT(ISNUMBER(SEARCH("OOS", J2))))'}]},
                    "format": {
                        "backgroundColor": {"red": 0.863, "green": 0.988, "blue": 0.906},
                        "textFormat": {"bold": True, "foregroundColor": {"red": 0.086, "green": 0.396, "blue": 0.204}}
                    }
                }
            },
            "index": 8
        }
    })
    # 10. Overall Status (Col O = index 14) All size live -> Green
    requests.append({
        "addConditionalFormatRule": {
            "rule": {
                "ranges": [{"sheetId": sheet_id, "startRowIndex": 1, "endRowIndex": row_count, "startColumnIndex": 14, "endColumnIndex": 15}],
                "booleanRule": {
                    "condition": {"type": "TEXT_EQ", "values": [{"userEnteredValue": "All size live"}]},
                    "format": {
                        "backgroundColor": {"red": 0.525, "green": 0.937, "blue": 0.675},
                        "textFormat": {"bold": True, "foregroundColor": {"red": 0.078, "green": 0.325, "blue": 0.176}}
                    }
                }
            },
            "index": 9
        }
    })
    # 11. Overall Status (Col O = index 14) All OOS -> Red
    requests.append({
        "addConditionalFormatRule": {
            "rule": {
                "ranges": [{"sheetId": sheet_id, "startRowIndex": 1, "endRowIndex": row_count, "startColumnIndex": 14, "endColumnIndex": 15}],
                "booleanRule": {
                    "condition": {"type": "TEXT_EQ", "values": [{"userEnteredValue": "All OOS"}]},
                    "format": {
                        "backgroundColor": {"red": 0.996, "green": 0.886, "blue": 0.886},
                        "textFormat": {"bold": True, "foregroundColor": {"red": 0.600, "green": 0.106, "blue": 0.106}}
                    }
                }
            },
            "index": 10
        }
    })
    # 12. Overall Status (Col O = index 14) Partial live -> Orange
    requests.append({
        "addConditionalFormatRule": {
            "rule": {
                "ranges": [{"sheetId": sheet_id, "startRowIndex": 1, "endRowIndex": row_count, "startColumnIndex": 14, "endColumnIndex": 15}],
                "booleanRule": {
                    "condition": {"type": "CUSTOM_FORMULA", "values": [{"userEnteredValue": '=AND(ISNUMBER(SEARCH("live", $O2)), $O2<>"All size live")'}]},
                    "format": {
                        "backgroundColor": {"red": 1.0, "green": 0.929, "blue": 0.835},
                        "textFormat": {"bold": True, "foregroundColor": {"red": 0.604, "green": 0.204, "blue": 0.071}}
                    }
                }
            },
            "index": 11
        }
    })

    try:
        spreadsheet.batch_update({"requests": requests})
    except Exception as e:
        logger.warning(f"Dashboard worksheet formatting notice: {e}")

def format_pipeline_worksheet(spreadsheet: gspread.Spreadsheet, ws: gspread.Worksheet, row_count: int):
    """Formats the Future_Pipeline worksheet in Google Sheets."""
    sheet_id = ws.id
    requests = []

    # Freeze row 1
    requests.append({
        "updateSheetProperties": {
            "properties": {"sheetId": sheet_id, "gridProperties": {"frozenRowCount": 1}},
            "fields": "gridProperties.frozenRowCount"
        }
    })

    # Clear formatting & values on any leftover rows beyond row_count
    requests.append({
        "updateCells": {
            "range": {
                "sheetId": sheet_id,
                "startRowIndex": row_count,
                "endRowIndex": max(row_count + 100, 200),
                "startColumnIndex": 0,
                "endColumnIndex": 15
            },
            "fields": "userEnteredFormat,userEnteredValue"
        }
    })

    # Column widths
    for s_col, e_col, w in PIPELINE_COL_WIDTHS:
        requests.append({
            "updateDimensionProperties": {
                "range": {"sheetId": sheet_id, "dimension": "COLUMNS", "startIndex": s_col, "endIndex": e_col},
                "properties": {"pixelSize": w},
                "fields": "pixelSize"
            }
        })

    # Header & Row heights
    requests.append({
        "updateDimensionProperties": {
            "range": {"sheetId": sheet_id, "dimension": "ROWS", "startIndex": 0, "endIndex": 1},
            "properties": {"pixelSize": 45},
            "fields": "pixelSize"
        }
    })
    requests.append({
        "updateDimensionProperties": {
            "range": {"sheetId": sheet_id, "dimension": "ROWS", "startIndex": 1, "endIndex": row_count},
            "properties": {"pixelSize": 30},
            "fields": "pixelSize"
        }
    })

    # Header styling
    requests.append({
        "repeatCell": {
            "range": {"sheetId": sheet_id, "startRowIndex": 0, "endRowIndex": 1, "startColumnIndex": 0, "endColumnIndex": 9},
            "cell": {
                "userEnteredFormat": {
                    "backgroundColor": {"red": 0.118, "green": 0.161, "blue": 0.231},
                    "textFormat": {"bold": True, "foregroundColor": {"red": 1.0, "green": 1.0, "blue": 1.0}, "fontSize": 11},
                    "horizontalAlignment": "CENTER", "verticalAlignment": "MIDDLE"
                }
            },
            "fields": "userEnteredFormat(backgroundColor,textFormat,horizontalAlignment,verticalAlignment)"
        }
    })

    # Data row default center alignment
    requests.append({
        "repeatCell": {
            "range": {"sheetId": sheet_id, "startRowIndex": 1, "endRowIndex": row_count, "startColumnIndex": 0, "endColumnIndex": 9},
            "cell": {
                "userEnteredFormat": {
                    "horizontalAlignment": "CENTER", "verticalAlignment": "MIDDLE", "wrapStrategy": "CLIP",
                    "textFormat": {"fontSize": 10}
                }
            },
            "fields": "userEnteredFormat(horizontalAlignment,verticalAlignment,wrapStrategy,textFormat.fontSize)"
        }
    })

    # Left align Active Variations / Colors (Col 3) and Comments (Col 8)
    for c_i in (3, 8):
        requests.append({
            "repeatCell": {
                "range": {"sheetId": sheet_id, "startRowIndex": 1, "endRowIndex": row_count, "startColumnIndex": c_i, "endColumnIndex": c_i + 1},
                "cell": {"userEnteredFormat": {"horizontalAlignment": "LEFT", "verticalAlignment": "MIDDLE"}},
                "fields": "userEnteredFormat(horizontalAlignment,verticalAlignment)"
            }
        })

    # Borders
    requests.append({
        "updateBorders": {
            "range": {"sheetId": sheet_id, "startRowIndex": 0, "endRowIndex": row_count, "startColumnIndex": 0, "endColumnIndex": 9},
            "top": {"style": "SOLID", "color": {"red": 0.58, "green": 0.64, "blue": 0.72}},
            "bottom": {"style": "SOLID", "color": {"red": 0.58, "green": 0.64, "blue": 0.72}},
            "left": {"style": "SOLID", "color": {"red": 0.58, "green": 0.64, "blue": 0.72}},
            "right": {"style": "SOLID", "color": {"red": 0.58, "green": 0.64, "blue": 0.72}},
            "innerHorizontal": {"style": "SOLID", "color": {"red": 0.70, "green": 0.75, "blue": 0.82}},
            "innerVertical": {"style": "SOLID", "color": {"red": 0.70, "green": 0.75, "blue": 0.82}}
        }
    })

    # Conditional formatting:
    # Catalog Status: Active on Amazon -> Green
    requests.append({
        "addConditionalFormatRule": {
            "rule": {
                "ranges": [{"sheetId": sheet_id, "startRowIndex": 1, "endRowIndex": row_count, "startColumnIndex": 2, "endColumnIndex": 3}],
                "booleanRule": {
                    "condition": {"type": "TEXT_CONTAINS", "values": [{"userEnteredValue": "Active"}]},
                    "format": {
                        "backgroundColor": {"red": 0.525, "green": 0.937, "blue": 0.675},
                        "textFormat": {"bold": True, "foregroundColor": {"red": 0.078, "green": 0.325, "blue": 0.176}}
                    }
                }
            },
            "index": 0
        }
    })
    # Catalog Status: Planned for Future Listing -> Purple
    requests.append({
        "addConditionalFormatRule": {
            "rule": {
                "ranges": [{"sheetId": sheet_id, "startRowIndex": 1, "endRowIndex": row_count, "startColumnIndex": 2, "endColumnIndex": 3}],
                "booleanRule": {
                    "condition": {"type": "TEXT_CONTAINS", "values": [{"userEnteredValue": "Planned"}]},
                    "format": {
                        "backgroundColor": {"red": 0.933, "green": 0.949, "blue": 1.0},
                        "textFormat": {"bold": True, "foregroundColor": {"red": 0.216, "green": 0.188, "blue": 0.639}}
                    }
                }
            },
            "index": 1
        }
    })

    try:
        spreadsheet.batch_update({"requests": requests})
    except Exception as e:
        logger.warning(f"Could not format Future_Pipeline worksheet: {e}")

def sync_to_google_sheet(sheet_id_or_url: Optional[str] = None) -> Dict[str, Any]:
    """
    Syncs Live_Dashboard, Size_Wise_Stock_Matrix, and Change_Log to Google Sheets in ONE SINGLE batch API call per sheet.
    Zero rate-limit risk.
    """
    client = get_gspread_client()
    if not client:
        return {"success": False, "message": "Google Service Account credentials not found (service_account.json)."}

    target_sheet = sheet_id_or_url or config.GOOGLE_SHEET_ID_OR_URL or os.getenv("GOOGLE_SHEET_ID_OR_URL", "")
    if not target_sheet.strip():
        return {"success": False, "message": "Google Sheet URL or ID is not configured. Please paste your Google Sheet URL in Settings."}

    try:
        if "http" in target_sheet:
            spreadsheet = client.open_by_url(target_sheet)
        else:
            spreadsheet = client.open_by_key(target_sheet)

        # -------------------------------------------------------------
        # 1. Sync Live_Dashboard Sheet (Primary classic format)
        # -------------------------------------------------------------
        ws_dash = None
        candidate_names = ["Live_Dashboard", "Clothing Price Monitoring Dashboard", "Dashboard"]
        for name in candidate_names:
            try:
                ws_dash = spreadsheet.worksheet(name)
                break
            except gspread.exceptions.WorksheetNotFound:
                pass

        if ws_dash is None:
            first_ws = spreadsheet.get_worksheet(0)
            if first_ws and first_ws.title not in ["Size_Wise_Stock_Matrix", "Change_Log"]:
                ws_dash = first_ws
            else:
                ws_dash = spreadsheet.add_worksheet(title="Live_Dashboard", rows=500, cols=16)

        try:
            ws_dash.update_title("Live_Dashboard")
            ws_dash.resize(rows=max(ws_dash.row_count, 500), cols=16)
        except Exception:
            pass

        # 1. Recover any existing comments from Google Sheets Live_Dashboard Col A before updating
        try:
            old_values = ws_dash.get_all_values()
            if old_values and len(old_values) > 1 and "comment" in str(old_values[0][0]).lower():
                comments_to_save = {}
                for r in old_values[1:]:
                    c_val = str(r[0]).strip()
                    m_sku = str(r[1]).strip() if len(r) > 1 else ""
                    c_code = str(r[2]).strip().split(" ")[0] if len(r) > 2 else ""
                    if c_val and m_sku:
                        p_sku_match = f"{m_sku}_{c_code}" if c_code != "Main" else m_sku
                        comments_to_save[p_sku_match] = c_val
                if comments_to_save:
                    database.save_all_style_comments(comments_to_save)
        except Exception as e:
            logger.warning(f"Could not recover comments from Google Sheets: {e}")

        # Automated Self-Healing Guard: Sanitize database integrity before pulling matrix
        auto_fixer.sanitize_database_integrity()

        matrix_data = database.get_style_matrix_summary()
        ALL_SIZES = ["XS", "S", "M", "L", "XL"]

        dash_headers = [
            "Comment", "Master SKU", "Color / Fabric Code", "Live Status",
            "Buy Box Winner", "Rating & Reviews", "Target ASP (₹)", "Target Deal (₹)", "Deal Status",
            "XS\n(Live Price)", "S\n(Live Price)", "M\n(Live Price)",
            "L\n(Live Price)", "XL\n(Live Price)",
            "Status", "Last Update Time & Date", "Amazon Link"
        ]
        dash_rows = [dash_headers]
        for m in matrix_data:
            r_vals = [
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
            for sz in ALL_SIZES:
                sz_info = m.get(f"size_{sz}", {})
                disp_val = sz_info.get("display_val", "-")
                asin = sz_info.get("asin")
                if asin and disp_val and disp_val != "-":
                    clean_disp = str(disp_val).replace('"', '""')
                    r_vals.append(f'=HYPERLINK("https://www.amazon.in/dp/{asin}", "{clean_disp}")')
                else:
                    r_vals.append(disp_val)
            r_vals.append(m.get("status_display", "All OOS"))
            r_vals.append(m.get("last_update", "Pending"))
            r_vals.append(m.get("amazon_link", ""))
            dash_rows.append(r_vals)

        # Automated Self-Healing Guard: Validate strict 17-column alignment & prevent column shifts
        dash_rows = auto_fixer.validate_and_align_dashboard_rows(dash_rows, expected_cols=17)

        # Single bulk API call for Live_Dashboard with formula execution
        ws_dash.update(values=dash_rows, range_name=f"A1:Q{len(dash_rows)}", value_input_option="USER_ENTERED")
        # Automated Self-Healing Guard: Purge trailing rows and unformat ghost cells
        auto_fixer.purge_google_sheet_trailing_rows(ws_dash, len(dash_rows))
        format_dashboard_worksheet(spreadsheet, ws_dash, len(dash_rows))

        # -------------------------------------------------------------
        # 2. Sync SKU_Listing_Details Sheet (Detailed 418 Listings)
        # -------------------------------------------------------------
        try:
            ws_sku = spreadsheet.worksheet("SKU_Listing_Details")
        except gspread.exceptions.WorksheetNotFound:
            try:
                ws_sku = spreadsheet.worksheet("Size_Wise_Stock_Matrix")
                ws_sku.update_title("SKU_Listing_Details")
            except Exception:
                ws_sku = spreadsheet.add_worksheet(title="SKU_Listing_Details", rows=500, cols=18)

        sku_headers = [
            "Seller SKU", "Size", "Parent Style SKU", "ASIN", "Product Title",
            "Stock Status", "Buybox Winner", "Deal (Active / Inactive)",
            "Target ASP (₹)", "Target Deal (₹)", "Mismatch in Deal", "Live Selling Price (₹)",
            "Price Status", "Style All-Sizes Stock Status", "Duplicate Listing?", "Issue Summary", "Last Checked At", "Amazon Link"
        ]
        listings = database.get_listings_list(limit=5000)

        # Precompute parent size breakdown
        parent_size_status = defaultdict(list)
        for it in listings:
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

        sku_rows = [sku_headers]
        for item in listings:
            dup_str = f"YES ({item.get('duplicate_details', 'Shared ASIN')})" if item.get("is_duplicate") == 1 else "No"
            live_p_str = item["live_price"] if item["live_price"] is not None else "N/A"
            size_summary_str = style_stock_breakdown.get(item["parent_sku"], "-")

            sku_rows.append([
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
            ])

        ws_sku.update(values=sku_rows, range_name=f"A1:R{len(sku_rows)}")
        # Automated Self-Healing Guard: Purge trailing rows and unformat ghost cells
        auto_fixer.purge_google_sheet_trailing_rows(ws_sku, len(sku_rows), max_clean_depth=600)

        # -------------------------------------------------------------
        # 3. Sync Change_Log Sheet
        # -------------------------------------------------------------
        try:
            ws_log = spreadsheet.worksheet("Change_Log")
        except gspread.exceptions.WorksheetNotFound:
            ws_log = spreadsheet.add_worksheet(title="Change_Log", rows=1000, cols=11)

        log_headers = [
            "Log ID", "Date & Time (IST)", "Seller SKU", "Size", "Style", "ASIN",
            "Event Type", "Previous Value", "New Value", "Severity", "Details"
        ]
        logs = database.get_change_log(limit=1000)
        log_rows = [log_headers]
        for l in logs:
            log_rows.append([
                l["id"], l["timestamp"], l.get("seller_sku") or "", l.get("size") or "",
                l.get("parent_sku") or "", l["asin"], l["event_type"],
                l["old_value"], l["new_value"], l["severity"], l["details"]
            ])

        ws_log.update(values=log_rows, range_name=f"A1:K{len(log_rows)}")
        # Automated Self-Healing Guard: Purge trailing rows and unformat ghost cells
        auto_fixer.purge_google_sheet_trailing_rows(ws_log, len(log_rows), max_clean_depth=1200)

        # -------------------------------------------------------------
        # 4. Sync Future_Pipeline Sheet (Master Catalog Pipeline)
        # -------------------------------------------------------------
        ws_pipe = None
        try:
            ws_pipe = spreadsheet.worksheet("Future_Pipeline")
        except gspread.exceptions.WorksheetNotFound:
            ws_pipe = spreadsheet.add_worksheet(title="Future_Pipeline", rows=100, cols=9)

        pipeline_data = database.get_future_pipeline_skus()
        pipe_headers = [
            "Master SKU", "Style Code", "Catalog Status", "Active Variations / Colors",
            "Planned Sizes", "Target ASP (₹)", "Target Deal (₹)", "Pipeline Stage", "Comments / Notes"
        ]
        pipe_rows = [pipe_headers]
        for p in pipeline_data:
            asp_s = f"₹{p['asp']:.0f}" if p["asp"] > 0 else "-"
            deal_s = f"₹{p['deal_price']:.0f}" if p["deal_price"] > 0 else "-"
            pipe_rows.append([
                p["master_sku"],
                p["style_code"],
                p["status"],
                p["colors_summary"],
                p["sizes"],
                asp_s,
                deal_s,
                p["stage"],
                p.get("notes", "")
            ])

        ws_pipe.update(values=pipe_rows, range_name=f"A1:I{len(pipe_rows)}")
        # Automated Self-Healing Guard: Purge trailing rows and unformat ghost cells
        auto_fixer.purge_google_sheet_trailing_rows(ws_pipe, len(pipe_rows), max_clean_depth=150)
        format_pipeline_worksheet(spreadsheet, ws_pipe, len(pipe_rows))

        logger.info(f"Successfully synced Live_Dashboard ({len(dash_rows)-1} listings), SKU Details, Change Log, and Future Pipeline to Google Sheets!")
        return {
            "success": True,
            "message": f"Successfully updated Live_Dashboard ({len(dash_rows)-1} listings), SKU Details, Change Log, and Future Pipeline ({len(pipe_rows)-1} SKUs) in Google Sheets."
        }

    except Exception as e:
        logger.error(f"Failed to sync Google Sheets: {e}")
        return {"success": False, "message": str(e)}
