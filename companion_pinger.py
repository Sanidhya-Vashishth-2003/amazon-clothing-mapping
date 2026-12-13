"""
Companion Keep-Alive Ping Service
Deploy this microservice as a second free web service on Render, Koyeb, Railway, or run locally.
It pings the Main Server every 12 minutes to keep it alive 24/7 ("active for eternity").
"""

import os
import time
import logging
import threading
import urllib.request
from http.server import HTTPServer, BaseHTTPRequestHandler

logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
logger = logging.getLogger("companion_pinger")

MAIN_SERVER_URL = os.getenv("MAIN_SERVER_URL", "http://localhost:8000")
PING_INTERVAL_SECONDS = int(os.getenv("PING_INTERVAL_SECONDS", "720")) # 12 minutes
PORT = int(os.getenv("PORT", "10000"))

class SimplePingHandler(BaseHTTPRequestHandler):
    def do_GET(self):
        if self.path in ("/ping", "/health", "/"):
            self.send_response(200)
            self.send_header("Content-type", "application/json")
            self.end_headers()
            self.wfile.write(b'{"status": "companion_alive", "role": "keep_alive_pinger"}')
        else:
            self.send_response(404)
            self.end_headers()

    def log_message(self, format, *args):
        # Silence default access logs
        return

def ping_loop():
    logger.info(f"Ping worker started. Targeting: {MAIN_SERVER_URL} every {PING_INTERVAL_SECONDS}s")
    # Wait 30 seconds before first ping
    time.sleep(30)
    
    while True:
        try:
            target = f"{MAIN_SERVER_URL.rstrip('/')}/ping"
            logger.info(f"Sending keep-alive ping to Main Server: {target}")
            req = urllib.request.Request(target, headers={"User-Agent": "CompanionKeepAlive/1.0"})
            with urllib.request.urlopen(req, timeout=15) as resp:
                logger.info(f"Main Server replied with HTTP {resp.status} - Kept alive!")
        except Exception as e:
            logger.warning(f"Failed to ping Main Server: {e}")

        time.sleep(PING_INTERVAL_SECONDS)

def main():
    # Start outbound ping loop in background thread
    worker = threading.Thread(target=ping_loop, daemon=True)
    worker.start()

    # Start inbound HTTP server to receive pings from Main Server
    server_address = ("", PORT)
    httpd = HTTPServer(server_address, SimplePingHandler)
    logger.info(f"Companion Ping Server listening on port {PORT}")
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        logger.info("Shutting down companion server.")
        httpd.server_close()

if __name__ == "__main__":
    main()
