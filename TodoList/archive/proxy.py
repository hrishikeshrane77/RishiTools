from http.server import SimpleHTTPRequestHandler, HTTPServer
import urllib.request, urllib.error

OLLAMA_BASE = "http://localhost:11434"
PORT = 8080

class Handler(SimpleHTTPRequestHandler):
    def log_message(self, format, *args):
        print(f"[proxy] {self.command} {self.path}", flush=True)

    def end_headers(self):
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        super().end_headers()

    def do_OPTIONS(self):
        self.send_response(204)
        self.end_headers()

    def _proxy(self, method):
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
            length = int(self.headers.get("Content-Length", 0))
            body = self.rfile.read(length) if length else b""
            headers["Content-Type"] = self.headers.get("Content-Type", "application/json")
        req = urllib.request.Request(target, data=body, headers=headers, method=method)
        try:
            with urllib.request.urlopen(req, timeout=60) as resp:
                data = resp.read()
                self.send_response(resp.status)
                self.send_header("Content-Type", resp.headers.get("Content-Type", "application/json"))
                self.end_headers()
                self.wfile.write(data)
        except urllib.error.HTTPError as e:
            self.send_response(e.code)
            self.send_header("Content-Type", "text/plain")
            self.end_headers()
            self.wfile.write(e.read())
        except Exception as e:
            print(f"[proxy] ERROR: {e}", flush=True)
            self.send_response(500)
            self.send_header("Content-Type", "text/plain")
            self.end_headers()
            self.wfile.write(str(e).encode())

    def do_GET(self):
        if self.path.startswith("/api/"):
            self._proxy("GET")
        else:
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
    print(f"[proxy] Running on http://localhost:{PORT}", flush=True)
    print(f"[proxy] Forwarding /api/* -> {OLLAMA_BASE}", flush=True)
    server = HTTPServer(("localhost", PORT), Handler)
    server.serve_forever()
