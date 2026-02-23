#!/usr/bin/env python3
"""Serve the project directory with CORS so Photopea can load images from localhost."""
import http.server
import os
import sys

class CORSRequestHandler(http.server.SimpleHTTPRequestHandler):
    def end_headers(self):
        self.send_header("Access-Control-Allow-Origin", "*")
        super().end_headers()

if __name__ == "__main__":
    os.chdir(os.path.join(os.path.dirname(__file__), ".."))
    port = int(sys.argv[1]) if len(sys.argv) > 1 else 8000
    with http.server.HTTPServer(("", port), CORSRequestHandler) as httpd:
        print(f"Serving at http://localhost:{port} with CORS")
        httpd.serve_forever()
