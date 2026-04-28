"""
BMO System - Biorepository Management & Organization
Reads C114_Samples.xlsx from the data/ folder and serves the dashboard.
"""

import json
import os
import sys
import webbrowser
from http.server import BaseHTTPRequestHandler, HTTPServer
from threading import Timer

try:
    import openpyxl
except ImportError:
    print("Installing openpyxl...")
    import subprocess
    subprocess.check_call([sys.executable, "-m", "pip", "install", "openpyxl", "--quiet"])
    import openpyxl

# ── Config ───────────────────────────────────────────────────────────────────

PORT      = 5050
DATA_DIR  = os.path.join(os.path.dirname(__file__), "data")
XLSX_FILE = os.path.join(DATA_DIR, "C114_Samples.xlsx")
STATIC_DIR = os.path.join(os.path.dirname(__file__), "static")

# Rename sheets for display — maps Excel sheet name → displayed name in the UI
SHEET_DISPLAY_NAMES = {
    "Sheet1": "C114 Samples",
}


# ── Excel reader ─────────────────────────────────────────────────────────────

def load_excel():
    if not os.path.exists(XLSX_FILE):
        raise FileNotFoundError(
            f"Cannot find: {XLSX_FILE}\n"
            f"Make sure C114_Samples.xlsx is inside the 'data' folder."
        )

    wb = openpyxl.load_workbook(XLSX_FILE, data_only=True, read_only=True)
    sheets = []

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        rows_iter = ws.iter_rows(values_only=True)

        # First row = headers
        headers = next(rows_iter, None)
        if not headers:
            continue

        # Clean headers — strip whitespace, skip None columns
        headers = [str(h).strip() if h is not None else None for h in headers]

        rows = []
        for raw_row in rows_iter:
            row = {}
            empty = True
            for i, val in enumerate(raw_row):
                if i >= len(headers):
                    break
                col = headers[i]
                if col is None:
                    continue
                cell_val = "" if val is None else str(val).strip()
                row[col] = cell_val
                if cell_val:
                    empty = False
            if not empty:
                rows.append(row)

        if rows:
            display_name = SHEET_DISPLAY_NAMES.get(sheet_name, sheet_name)
            sheets.append({"name": display_name, "rows": rows})

    wb.close()
    return sheets


# ── HTTP handler ──────────────────────────────────────────────────────────────

class Handler(BaseHTTPRequestHandler):

    def log_message(self, format, *args):
        # Suppress default request logging — keep terminal clean
        pass

    def do_GET(self):
        path = self.path.split("?")[0]

        if path == "/" or path == "/index.html":
            self.serve_file(os.path.join(STATIC_DIR, "index.html"), "text/html")

        elif path == "/api/inventory":
            self.serve_json()

        else:
            self.send_response(404)
            self.end_headers()

    def serve_file(self, filepath, content_type):
        if not os.path.exists(filepath):
            self.send_response(404)
            self.end_headers()
            return
        with open(filepath, "rb") as f:
            content = f.read()
        self.send_response(200)
        self.send_header("Content-Type", content_type + "; charset=utf-8")
        self.send_header("Content-Length", str(len(content)))
        self.end_headers()
        self.wfile.write(content)

    def serve_json(self):
        try:
            data = load_excel()
            body = json.dumps(data, ensure_ascii=False).encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "application/json")
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Access-Control-Allow-Origin", "*")
            self.end_headers()
            self.wfile.write(body)
        except FileNotFoundError as e:
            self.send_error_json(404, str(e))
        except Exception as e:
            self.send_error_json(500, f"Error reading Excel file: {e}")

    def send_error_json(self, code, message):
        body = json.dumps({"error": message}).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)


# ── Main ──────────────────────────────────────────────────────────────────────

def open_browser():
    webbrowser.open(f"http://localhost:{PORT}")

if __name__ == "__main__":
    # Quick check before starting
    if not os.path.exists(XLSX_FILE):
        print(f"\n  ERROR: Could not find data/C114_Samples.xlsx")
        print(f"  Make sure the file is in the 'data' folder next to server.py\n")
        input("Press Enter to exit...")
        sys.exit(1)

    print(f"\n  BMO System")
    print(f"  ──────────────────────────────")
    print(f"  Reading:  data/C114_Samples.xlsx")
    print(f"  Server:   http://localhost:{PORT}")
    print(f"\n  Opening browser...")
    print(f"  Press Ctrl+C to stop\n")

    Timer(1.0, open_browser).start()

    try:
        server = HTTPServer(("localhost", PORT), Handler)
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n  Server stopped.")
