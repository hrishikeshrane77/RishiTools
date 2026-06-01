from http.server import SimpleHTTPRequestHandler, HTTPServer
import urllib.request
import urllib.error

OLLAMA_BASE = "http://localhost:11434"

class Handler(SimpleHTTPRequestHandler):
    def end_headers(self):
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        super().end_headers()

    def do_OPTIONS(self):
        self.send_response(204)
        self.end_headers()

    def _proxy_request(self, method):
        target_path = self.path
        if target_path == "/ollama":
            target_path = "/api/generate"
        elif not target_path.startswith("/api/"):
            self.send_response(404)
            self.end_headers()
            return

        body = None
        headers = {}
        if method in ("POST", "PUT", "PATCH"):
            length = int(self.headers.get("Content-Length", 0))
            body = self.rfile.read(length)
            content_type = self.headers.get("Content-Type", "application/json")
            headers["Content-Type"] = content_type

        req = urllib.request.Request(
            OLLAMA_BASE + target_path,
            data=body,
            headers=headers,
            method=method,
        )

        try:
            with urllib.request.urlopen(req) as resp:
                data = resp.read()
                self.send_response(resp.status)
                self.send_header("Content-Type", resp.headers.get("Content-Type", "application/json"))
                self.end_headers()
                self.wfile.write(data)
        except urllib.error.HTTPError as e:
            self.send_response(e.code)
            self.send_header("Content-Type", e.headers.get("Content-Type", "text/plain"))
            self.end_headers()
            self.wfile.write(e.read())
        except Exception as e:
            self.send_response(500)
            self.send_header("Content-Type", "text/plain")
            self.end_headers()
            self.wfile.write(str(e).encode())

    def do_GET(self):
        if self.path.startswith("/api/"):
            self._proxy_request("GET")
        else:
            super().do_GET()

    def do_POST(self):
        if self.path == "/ollama" or self.path.startswith("/api/"):
            self._proxy_request("POST")
        else:
            self.send_response(404)
            self.end_headers()

if __name__ == "__main__":
    server = HTTPServer(("localhost", 8080), Handler)
    print("Serving app and proxy at http://localhost:8080")
    server.serve_forever()
