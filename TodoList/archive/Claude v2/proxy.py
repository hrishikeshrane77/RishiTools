from http.server import SimpleHTTPRequestHandler, HTTPServer
import urllib.request
import urllib.error
import json
import os
import sys

OLLAMA_BASE = "http://localhost:11434"
PORT = 8080
DATA_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "tasks.json")

class Handler(SimpleHTTPRequestHandler):

    def log_message(self, format, *args):
        print(f"[proxy] {self.command} {self.path}", flush=True)

    def _cors_headers(self):
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Headers", "Content-Type, X-Save-Path")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")

    def end_headers(self):
        self._cors_headers()
        super().end_headers()

    def do_OPTIONS(self):
        self.send_response(204)
        self._cors_headers()
        super().end_headers()

    def _read_body(self):
        length = int(self.headers.get("Content-Length", 0))
        return self.rfile.read(length) if length else b""

    def _send_json(self, code, obj):
        body = json.dumps(obj).encode()
        self.send_response(code)
        self.send_header("Content-Type", "application/json")
        self.end_headers()
        self.wfile.write(body)

    def _resolve_path(self):
        custom = self.headers.get("X-Save-Path", "").strip()
        if custom:
            return os.path.expandvars(custom)
        return DATA_FILE

    def _handle_data_get(self):
        target = self._resolve_path()
        if os.path.exists(target):
            with open(target, "r", encoding="utf-8") as f:
                raw = f.read()
            self.send_response(200)
            self.send_header("Content-Type", "application/json")
            self.send_header("X-Data-File", target)
            self.end_headers()
            self.wfile.write(raw.encode())
            print(f"[proxy] loaded from {target}", flush=True)
        else:
            self._send_json(404, {"error": "no data file yet", "path": target})

    def _handle_data_post(self):
        body = self._read_body()
        target = self._resolve_path()
        try:
            parsed = json.loads(body)
            os.makedirs(os.path.dirname(os.path.abspath(target)), exist_ok=True)
            with open(target, "w", encoding="utf-8") as f:
                json.dump(parsed, f, indent=2, ensure_ascii=False)
            self._send_json(200, {"ok": True, "file": target})
            print(f"[proxy] saved to {target} ({len(body)} bytes)", flush=True)
        except Exception as e:
            print(f"[proxy] save error: {e}", flush=True)
            self._send_json(500, {"error": str(e), "path": target})

    def _proxy_ollama(self, method):
        path = self.path.split("?")[0]
        if path in ("/ollama", "/ollama/"):
            path = "/api/generate"
        if not path.startswith("/api/"):
            self.send_response(404)
            self.send_header("Content-Type", "text/plain")
            self.end_headers()
            self.wfile.write(b"Not an API path")
            return

        target = OLLAMA_BASE + path
        print(f"[proxy] -> {target}", flush=True)

        body = None
        headers = {}
        if method in ("POST", "PUT", "PATCH"):
            body = self._read_body()
            headers["Content-Type"] = self.headers.get("Content-Type", "application/json")

        req = urllib.request.Request(target, data=body, headers=headers, method=method)
        try:
            with urllib.request.urlopen(req, timeout=120) as resp:
                data = resp.read()
                print(f"[proxy] Ollama {resp.status} ({len(data)} bytes)", flush=True)
                self.send_response(resp.status)
                self.send_header("Content-Type", resp.headers.get("Content-Type", "application/json"))
                self.end_headers()
                self.wfile.write(data)
        except urllib.error.HTTPError as e:
            err = e.read()
            print(f"[proxy] Ollama HTTP {e.code}: {err[:300]}", flush=True)
            self.send_response(e.code)
            self.send_header("Content-Type", "application/json")
            self.end_headers()
            self.wfile.write(err)
        except Exception as e:
            print(f"[proxy] ERROR: {e}", flush=True)
            self.send_response(500)
            self.send_header("Content-Type", "text/plain")
            self.end_headers()
            self.wfile.write(str(e).encode())

    def do_GET(self):
        if self.path.split("?")[0] == "/data":
            self._handle_data_get()
        elif self.path.startswith("/api/"):
            self._proxy_ollama("GET")
        else:
            super().do_GET()

    def do_POST(self):
        if self.path.split("?")[0] == "/data":
            self._handle_data_post()
        elif self.path == "/ollama" or self.path.startswith("/api/"):
            self._proxy_ollama("POST")
        else:
            self.send_response(404)
            self.send_header("Content-Type", "text/plain")
            self.end_headers()
            self.wfile.write(b"Not found")

if __name__ == "__main__":
    print(f"[proxy] Running on http://localhost:{PORT}", flush=True)
    print(f"[proxy] Forwarding /api/* -> {OLLAMA_BASE}", flush=True)
    print(f"[proxy] Data file: {DATA_FILE}", flush=True)
    try:
        server = HTTPServer(("localhost", PORT), Handler)
        server.serve_forever()
    except OSError as e:
        print(f"[proxy] FAILED to bind port {PORT}: {e}", flush=True)
        sys.exit(1)
