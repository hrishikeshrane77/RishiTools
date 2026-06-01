from http.server import SimpleHTTPRequestHandler, HTTPServer
import urllib.request
import urllib.error
import sys

OLLAMA_BASE = "http://localhost:11434"
PORT = 8080

class Handler(SimpleHTTPRequestHandler):

    def log_message(self, format, *args):
        print(f"[proxy] {self.command} {self.path} -> {format % args}", flush=True)

    def end_headers(self):
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        super().end_headers()

    def do_OPTIONS(self):
        self.send_response(204)
        self.end_headers()

    def _proxy(self, method):
        path = self.path.split("?")[0]  # strip query string

        # normalise path
        if path in ("/ollama", "/ollama/"):
            path = "/api/generate"

        if not path.startswith("/api/"):
            print(f"[proxy] 404 — not an /api/ path: {path}", flush=True)
            self.send_response(404)
            self.send_header("Content-Type", "text/plain")
            self.end_headers()
            self.wfile.write(b"Not an API path")
            return

        target = OLLAMA_BASE + path
        print(f"[proxy] forwarding {method} {path} -> {target}", flush=True)

        body = None
        headers = {}
        if method in ("POST", "PUT", "PATCH"):
            length = int(self.headers.get("Content-Length", 0))
            body = self.rfile.read(length) if length else b""
            headers["Content-Type"] = self.headers.get("Content-Type", "application/json")

        req = urllib.request.Request(target, data=body, headers=headers, method=method)

        try:
            with urllib.request.urlopen(req, timeout=60) as resp:
                data = resp.read()
                print(f"[proxy] Ollama replied {resp.status}, {len(data)} bytes", flush=True)
                self.send_response(resp.status)
                ct = resp.headers.get("Content-Type", "application/json")
                self.send_header("Content-Type", ct)
                self.end_headers()
                self.wfile.write(data)
        except urllib.error.HTTPError as e:
            body = e.read()
            print(f"[proxy] Ollama HTTP error {e.code}: {body[:200]}", flush=True)
            self.send_response(e.code)
            self.send_header("Content-Type", "text/plain")
            self.end_headers()
            self.wfile.write(body)
        except Exception as e:
            print(f"[proxy] Error: {e}", flush=True)
            self.send_response(500)
            self.send_header("Content-Type", "text/plain")
            self.end_headers()
            self.wfile.write(str(e).encode())

    def do_GET(self):
        if self.path.startswith("/api/"):
            self._proxy("GET")
        else:
            # serve static files (the HTML)
            super().do_GET()

    def do_POST(self):
        if self.path == "/ollama" or self.path.startswith("/api/"):
            self._proxy("POST")
        else:
            self.send_response(404)
            self.send_header("Content-Type", "text/plain")
            self.end_headers()
            self.wfile.write(b"Not found")

if __name__ == "__main__":
    print(f"[proxy] Starting on http://localhost:{PORT}", flush=True)
    print(f"[proxy] Forwarding /api/* to {OLLAMA_BASE}", flush=True)
    print(f"[proxy] Serving files from current directory", flush=True)
    try:
        server = HTTPServer(("localhost", PORT), Handler)
        server.serve_forever()
    except OSError as e:
        print(f"[proxy] FAILED to bind port {PORT}: {e}", flush=True)
        print(f"[proxy] Is something else running on port {PORT}?", flush=True)
        sys.exit(1)
