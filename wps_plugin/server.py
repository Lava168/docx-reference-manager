"""
Local HTTP server bridge for WPS Add-in <-> Python backend communication.

Run this server before using the WPS plugin in HTTP mode:
    python server.py

The server listens on http://127.0.0.1:5100 and provides two endpoints:
    POST /analyze  - Analyze citations in a .docx file
    POST /reorder  - Reorder references in a .docx file
"""

import json
import os
import shutil
from http.server import HTTPServer, BaseHTTPRequestHandler

import sys
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

from ref_manager.analyzer import CitationAnalyzer
from ref_manager.reorder import ReferenceReorderer

HOST = "127.0.0.1"
PORT = 5100


class RequestHandler(BaseHTTPRequestHandler):

    def do_POST(self):
        length = int(self.headers.get("Content-Length", 0))
        body = self.rfile.read(length)
        try:
            data = json.loads(body) if body else {}
        except json.JSONDecodeError:
            self._send_error(400, "Invalid JSON")
            return

        if self.path == "/analyze":
            self._handle_analyze(data)
        elif self.path == "/reorder":
            self._handle_reorder(data)
        else:
            self._send_error(404, f"Unknown endpoint: {self.path}")

    def do_OPTIONS(self):
        self.send_response(200)
        self._set_cors()
        self.end_headers()

    def _handle_analyze(self, data):
        path = data.get("path")
        heading = data.get("heading")
        if not path or not os.path.isfile(path):
            self._send_error(400, f"File not found: {path}")
            return

        headings = [heading] if heading else None
        analyzer = CitationAnalyzer(ref_headings=headings)
        report = analyzer.analyze_file(path)

        self._send_json({
            "total_citations": report.total_citations,
            "unique_citations": report.unique_citations,
            "total_references": report.total_references,
            "cited_refs": report.cited_refs,
            "uncited_refs": report.uncited_refs,
            "order_violations": report.order_violations,
            "is_sequential": report.is_sequential,
            "appearance_order": report.appearance_order,
        })

    def _handle_reorder(self, data):
        path = data.get("path")
        output = data.get("output")
        heading = data.get("heading")
        backup = data.get("backup", True)

        if not path or not os.path.isfile(path):
            self._send_error(400, f"File not found: {path}")
            return

        if not output:
            base, ext = os.path.splitext(path)
            output = f"{base}_reordered{ext}"

        if backup:
            backup_path = path + ".bak"
            shutil.copy2(path, backup_path)

        headings = [heading] if heading else None
        reorderer = ReferenceReorderer(ref_headings=headings)
        result = reorderer.reorder(path, output)

        self._send_json({
            "citations_updated": result.citations_updated,
            "refs_reordered": result.refs_reordered,
            "uncited_refs": result.uncited_refs,
            "output_path": result.output_path,
        })

    def _send_json(self, data, code=200):
        body = json.dumps(data, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self._set_cors()
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", len(body))
        self.end_headers()
        self.wfile.write(body)

    def _send_error(self, code, msg):
        self._send_json({"error": msg}, code)

    def _set_cors(self):
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "POST, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")

    def log_message(self, fmt, *args):
        print(f"[RefManager] {args[0]} {args[1]} {args[2]}")


def main():
    server = HTTPServer((HOST, PORT), RequestHandler)
    print(f"Reference Manager server running on http://{HOST}:{PORT}")
    print("Endpoints:")
    print(f"  POST /analyze  - Analyze citations")
    print(f"  POST /reorder  - Reorder references")
    print(f"Press Ctrl+C to stop.\n")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nServer stopped.")
        server.server_close()


if __name__ == "__main__":
    main()
