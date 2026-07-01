#!/usr/bin/env python3
"""Local-only server for CVtype, including reliable legacy .doc extraction on macOS."""

import json
import os
import subprocess
import tempfile
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

ROOT = Path(__file__).resolve().parent
HOST = "127.0.0.1"
PORT = 8765
MAX_FILE_SIZE = 15 * 1024 * 1024


class CVHandler(SimpleHTTPRequestHandler):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=str(ROOT), **kwargs)

    def send_json(self, status, payload):
        data = json.dumps(payload).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(data)

    def do_POST(self):
        if self.path != "/extract-doc":
            self.send_json(404, {"error": "Not found"})
            return

        try:
            length = int(self.headers.get("Content-Length", "0"))
        except ValueError:
            length = 0
        if not 0 < length <= MAX_FILE_SIZE:
            self.send_json(400, {"error": "The .doc file must be smaller than 15 MB."})
            return

        document = self.rfile.read(length)
        try:
            with tempfile.TemporaryDirectory(prefix="cvtype-") as temp_dir:
                source = Path(temp_dir) / "cv.doc"
                output = Path(temp_dir) / "cv.txt"
                source.write_bytes(document)
                result = subprocess.run(
                    ["/usr/bin/textutil", "-convert", "txt", "-encoding", "UTF-8", "-output", str(output), str(source)],
                    capture_output=True,
                    text=True,
                    timeout=30,
                    check=False,
                )
                if result.returncode != 0 or not output.exists():
                    raise RuntimeError("Word could not read this legacy document.")
                text = output.read_text(encoding="utf-8", errors="replace").strip()
                if not text:
                    raise RuntimeError("No readable text was found in this document.")
            self.send_json(200, {"text": text})
        except (RuntimeError, subprocess.TimeoutExpired) as error:
            self.send_json(422, {"error": f"{error} Try saving the file as .docx."})


class ReusableServer(ThreadingHTTPServer):
    allow_reuse_address = True


if __name__ == "__main__":
    os.chdir(ROOT)
    server = ReusableServer((HOST, PORT), CVHandler)
    print(f"CVtype is running at http://{HOST}:{PORT}/")
    print("Keep this window open while using CVtype. Press Control-C to stop.")
    server.serve_forever()
