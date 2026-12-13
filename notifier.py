import urllib.request
import urllib.parse
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
import logging
from typing import List, Dict, Any
import config

logger = logging.getLogger("notifier")

def send_whatsapp_alert(message: str) -> bool:
    """Sends WhatsApp message via CallMeBot (100% Free)."""
    if not config.CALLMEBOT_ENABLED or not config.CALLMEBOT_PHONE or not config.CALLMEBOT_API_KEY:
        return False

    phone = config.CALLMEBOT_PHONE.replace("+", "").replace(" ", "").replace("-", "")
    api_key = config.CALLMEBOT_API_KEY.strip()
    encoded_text = urllib.parse.quote(message)

    url = f"https://api.callmebot.com/whatsapp.php?phone={phone}&text={encoded_text}&apikey={api_key}"

    try:
        req = urllib.request.Request(url, headers={"User-Agent": "ClothingMappingSentinel/1.0"})
        with urllib.request.urlopen(req, timeout=10) as resp:
            body = resp.read().decode("utf-8", errors="ignore")
            if "Message queued" in body or "ok" in body.lower() or resp.status == 200:
                logger.info("WhatsApp alert sent successfully via CallMeBot.")
                return True
            else:
                logger.warning(f"CallMeBot response: {body}")
                return False
    except Exception as e:
        logger.error(f"Failed to send CallMeBot WhatsApp alert: {e}")
        return False

def send_email_alert(subject: str, text_content: str, html_content: str) -> bool:
    """Sends email alert via SMTP (e.g., Gmail App Password)."""
    if not config.EMAIL_NOTIFICATIONS_ENABLED or not config.SMTP_USER or not config.SMTP_PASS or not config.ALERT_RECIPIENT_EMAIL:
        return False

    msg = MIMEMultipart("alternative")
    msg["Subject"] = subject
    msg["From"] = f"{config.BRAND_NAME} Sentinel <{config.SMTP_USER}>"
    msg["To"] = config.ALERT_RECIPIENT_EMAIL

    part1 = MIMEText(text_content, "plain")
    part2 = MIMEText(html_content, "html")
    msg.attach(part1)
    msg.attach(part2)

    try:
        if config.SMTP_PORT == 465:
            server = smtplib.SMTP_SSL(config.SMTP_HOST, config.SMTP_PORT, timeout=15)
        else:
            server = smtplib.SMTP(config.SMTP_HOST, config.SMTP_PORT, timeout=15)
            server.ehlo()
            server.starttls()
            server.ehlo()

        server.login(config.SMTP_USER, config.SMTP_PASS)
        server.sendmail(config.SMTP_USER, [config.ALERT_RECIPIENT_EMAIL], msg.as_string())
        server.quit()
        logger.info(f"Email alert sent successfully to {config.ALERT_RECIPIENT_EMAIL}")
        return True
    except Exception as e:
        logger.error(f"Failed to send email alert: {e}")
        return False

def send_telegram_alert(message: str) -> bool:
    """Sends bonus Telegram alert if configured."""
    if not config.TELEGRAM_ENABLED or not config.TELEGRAM_BOT_TOKEN or not config.TELEGRAM_CHAT_ID:
        return False

    url = f"https://api.telegram.org/bot{config.TELEGRAM_BOT_TOKEN}/sendMessage"
    payload = urllib.parse.urlencode({
        "chat_id": config.TELEGRAM_CHAT_ID,
        "text": message,
        "parse_mode": "HTML"
    }).encode("utf-8")

    try:
        req = urllib.request.Request(url, data=payload, headers={"Content-Type": "application/x-www-form-urlencoded"})
        with urllib.request.urlopen(req, timeout=10) as resp:
            return resp.status == 200
    except Exception as e:
        logger.error(f"Failed to send Telegram alert: {e}")
        return False

def dispatch_new_issues_alert(events: List[Dict[str, Any]]):
    """
    Dispatches WhatsApp, Email, and Telegram notifications for newly detected issues.
    """
    if not events:
        return

    critical_events = [e for e in events if e.get("severity") in ("CRITICAL", "WARNING")]
    if not critical_events:
        return

    # 1. WhatsApp Summary (Top 5)
    wa_lines = [f"🚨 *{config.BRAND_NAME} Apparel Alert!* ({len(critical_events)} issues detected)"]
    for ev in critical_events[:5]:
        asin = ev["asin"]
        sku = ev.get("seller_sku") or asin
        sz = ev.get("size") or ""
        sz_text = f" [{sz}]" if sz else ""
        etype = ev["event_type"].replace("_", " ")
        details = ev["details"]
        wa_lines.append(f"\n• *{sku}*{sz_text} ({etype}): {details}\nLink: https://amazon.in/dp/{asin}")

    if len(critical_events) > 5:
        wa_lines.append(f"\n...and {len(critical_events) - 5} more issues. View live dashboard!")

    wa_msg = "\n".join(wa_lines)
    send_whatsapp_alert(wa_msg)

    # 2. Email Notification
    subject = f"🚨 {config.BRAND_NAME} Alert: {len(critical_events)} Issue(s) Detected (Authorized: {config.AUTHORIZED_SELLER})"
    
    text_lines = [f"{config.BRAND_NAME} Apparel Sentinel Alert\nTotal Issues: {len(critical_events)}\n"]
    for ev in critical_events:
        text_lines.append(f"- SKU: {ev.get('seller_sku')} | Size: {ev.get('size')} | {ev['event_type']} | {ev['details']} | Link: https://amazon.in/dp/{ev['asin']}")
    text_content = "\n".join(text_lines)

    rows_html = ""
    for ev in critical_events:
        color = "#fee2e2" if ev.get("severity") == "CRITICAL" else "#fef9c3"
        badge_color = "#dc2626" if ev.get("severity") == "CRITICAL" else "#ca8a04"
        asin = ev['asin']
        sku = ev.get('seller_sku', asin)
        size = ev.get('size', '-')
        rows_html += f"""
        <tr style="border-bottom: 1px solid #e2e8f0; background: {color};">
            <td style="padding: 10px; font-weight: bold;"><a href="https://amazon.in/dp/{asin}" target="_blank">{sku}</a></td>
            <td style="padding: 10px; text-align: center; font-weight: bold;">{size}</td>
            <td style="padding: 10px; font-family: monospace;">{asin}</td>
            <td style="padding: 10px;"><span style="background: {badge_color}; color: white; padding: 3px 8px; border-radius: 4px; font-size: 11px; font-weight: bold;">{ev['event_type']}</span></td>
            <td style="padding: 10px;">{ev.get('details', '')}</td>
            <td style="padding: 10px; color: #64748b; font-size: 12px;">{ev.get('timestamp', '')}</td>
        </tr>
        """

    html_content = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <meta charset="utf-8">
        <style>
            body {{ font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif; color: #1e293b; background: #f8fafc; padding: 20px; }}
            .container {{ max-width: 860px; margin: 0 auto; background: #ffffff; border-radius: 8px; border: 1px solid #e2e8f0; overflow: hidden; }}
            .header {{ background: #1e293b; color: #ffffff; padding: 20px; }}
            .content {{ padding: 20px; }}
            table {{ width: 100%; border-collapse: collapse; margin-top: 15px; font-size: 13px; }}
            th {{ background: #f1f5f9; padding: 10px; text-align: left; font-size: 12px; color: #475569; }}
        </style>
    </head>
    <body>
        <div class="container">
            <div class="header">
                <h2 style="margin: 0;">🚨 Amazon Clothing Mapping — Price &amp; Size Sentinel</h2>
                <p style="margin: 5px 0 0 0; color: #94a3b8; font-size: 13px;">Target Sellers: {config.AUTHORIZED_SELLER} &amp; {config.COMPANY_SELLER} | Detected {len(critical_events)} issues</p>
            </div>
            <div class="content">
                <p>The monitoring engine detected live issues during the latest cycle:</p>
                <table>
                    <thead>
                        <tr>
                            <th>Seller SKU</th>
                            <th>Size</th>
                            <th>ASIN</th>
                            <th>Issue Type</th>
                            <th>Details</th>
                            <th>Timestamp</th>
                        </tr>
                    </thead>
                    <tbody>
                        {rows_html}
                    </tbody>
                </table>
                <p style="margin-top: 25px; font-size: 12px; color: #64748b;">
                    View live status anytime on your Clothing Mapping Web Dashboard.
                </p>
            </div>
        </div>
    </body>
    </html>
    """

    send_email_alert(subject, text_content, html_content)
    send_telegram_alert(f"🚨 <b>{config.BRAND_NAME} Alert:</b> {len(critical_events)} issues detected.\n" + "\n".join([f"• <code>{e.get('seller_sku', e['asin'])}</code> [{e.get('size', '')}]: {e['details']}" for e in critical_events[:5]]))
