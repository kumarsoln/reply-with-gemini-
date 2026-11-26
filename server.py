#!/usr/bin/env python3
"""
Lightweight local HTTPS server for the Reply with Gemini Outlook Add-in.
Uses Python's built-in http.server + openssl (no Node.js required).
"""

import http.server
import os
import ssl
import subprocess
import sys

PORT = 8443
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CERT_FILE = os.path.join(BASE_DIR, "localhost.crt")
KEY_FILE = os.path.join(BASE_DIR, "localhost.key")


def ensure_cert():
    if os.path.exists(CERT_FILE) and os.path.exists(KEY_FILE):
        return
    print("Generating self-signed localhost SSL certificate...")
    cmd = [
        "openssl", "req", "-x509", "-newkey", "rsa:2048",
        "-keyout", KEY_FILE,
        "-out", CERT_FILE,
        "-days", "365",
        "-nodes",
        "-subj", "/CN=localhost",
        "-addext", "subjectAltName=DNS:localhost,IP:127.0.0.1",
    ]
    subprocess.run(cmd, check=True)
    print("\nCertificate created:")
    print(f"  {CERT_FILE}")
    print("\nIMPORTANT (one-time step on macOS):")
    print("Run this command in Terminal to trust the certificate so Outlook loads the add-in:")
    print(f'  sudo security add-trusted-cert -d -r trustRoot -k /Library/Keychains/System.keychain "{CERT_FILE}"\n')


class CORSHandler(http.server.SimpleHTTPRequestHandler):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=BASE_DIR, **kwargs)

    def end_headers(self):
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Cache-Control", "no-store")
        super().end_headers()


def main():
    ensure_cert()
    server_address = ("localhost", PORT)
    httpd = http.server.ThreadingHTTPServer(server_address, CORSHandler)
    context = ssl.SSLContext(ssl.PROTOCOL_TLS_SERVER)
    context.load_cert_chain(certfile=CERT_FILE, keyfile=KEY_FILE)
    httpd.socket = context.wrap_socket(httpd.socket, server_side=True)

    print(f"Serving Reply with Gemini add-in at https://localhost:{PORT}/taskpane.html")
    print("Keep this window open while using the add-in in Outlook. Press Ctrl+C to stop.")
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\nServer stopped.")
        sys.exit(0)


if __name__ == "__main__":
    main()
