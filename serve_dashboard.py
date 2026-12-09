"""Serve the dashboard and its manual refresh button on this computer."""

from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, HTTPServer
import json
import subprocess
import sys
import webbrowser

from update_dashboard import ROOT


ADDRESS = "127.0.0.1"
PORT = 43871
HOST = f"{ADDRESS}:{PORT}"
URL = f"http://{HOST}"
OUTPUT = ROOT / "dashboard.html"


class DashboardHandler(BaseHTTPRequestHandler):
    def reply(self, status, body, content_type):
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        if self.headers.get("Host") != HOST or self.path not in ("/", "/dashboard.html"):
            self.send_error(HTTPStatus.NOT_FOUND)
            return
        try:
            report = OUTPUT.read_bytes()
        except OSError:
            self.send_error(HTTPStatus.SERVICE_UNAVAILABLE)
            return
        self.reply(HTTPStatus.OK, report, "text/html; charset=utf-8")

    def do_POST(self):
        if (self.path != "/refresh" or self.headers.get("Host") != HOST
                or self.headers.get("Origin") != URL or self.headers.get("X-Salon-Refresh") != "1"):
            self.send_error(HTTPStatus.FORBIDDEN)
            return
        try:
            before = OUTPUT.stat().st_mtime_ns
            run = subprocess.run([sys.executable, str(ROOT / "update_dashboard.py")], timeout=45, check=False)
            if run.returncode:
                raise RuntimeError("import failed")
            message = {"changed": OUTPUT.stat().st_mtime_ns != before}
            status = HTTPStatus.OK
        except (OSError, RuntimeError, subprocess.TimeoutExpired):
            message = {"error": "Проверьте sales.xlsx и журнал dashboard-update.log."}
            status = HTTPStatus.INTERNAL_SERVER_ERROR
        self.reply(status, json.dumps(message, ensure_ascii=False).encode("utf-8"), "application/json; charset=utf-8")


if __name__ == "__main__":
    with HTTPServer((ADDRESS, PORT), DashboardHandler) as server:
        print(URL, flush=True)
        if "--no-browser" not in sys.argv:
            webbrowser.open(URL)
        try:
            server.serve_forever()
        except KeyboardInterrupt:
            pass
