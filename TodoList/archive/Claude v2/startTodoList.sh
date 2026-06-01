#!/usr/bin/env bash
# ─────────────────────────────────────────────
#  Rishi TodoList — all-in-one launcher
#  • checks Ollama is running
#  • kills anything on port 8080
#  • writes proxy.py inline (no separate file needed)
#  • starts proxy, verifies it, opens browser
# ─────────────────────────────────────────────

set -euo pipefail

TOOLS_DIR="/c/Hrishi/RishiTools/TodoList"
HTML_FILE="RishiTodoList.html"
PROXY_FILE="proxy.py"
OLLAMA_URL="http://localhost:11434/api/version"
APP_URL="http://localhost:8080/${HTML_FILE}"
PROXY_LOG="/tmp/rishi-proxy.log"
PORT=8080

# ── 1. Go to app directory ──────────────────
cd "$TOOLS_DIR" || { echo "ERROR: Directory not found: $TOOLS_DIR"; exit 1; }

# ── 2. Check HTML file exists ───────────────
if [ ! -f "$HTML_FILE" ]; then
  echo "ERROR: $HTML_FILE not found in $TOOLS_DIR"
  exit 1
fi

# ── 3. Check Ollama is running ──────────────
echo "Checking Ollama..."
if ! curl -fsS "$OLLAMA_URL" >/dev/null 2>&1; then
  echo ""
  echo "  Ollama is not responding at $OLLAMA_URL"
  echo "  Please start Ollama first:"
  echo "    ollama serve"
  echo ""
  exit 1
fi
echo "  Ollama OK"

# ── 4. Kill anything already on port 8080 ───
echo "Checking port $PORT..."
if command -v lsof >/dev/null 2>&1; then
  PIDS=$(lsof -ti tcp:$PORT 2>/dev/null || true)
  if [ -n "$PIDS" ]; then
    echo "  Stopping existing process on port $PORT (PID: $PIDS)..."
    echo "$PIDS" | xargs kill -9 2>/dev/null || true
    sleep 1
  fi
elif command -v netstat >/dev/null 2>&1; then
  # fallback for systems without lsof
  PIDS=$(netstat -tlnp 2>/dev/null | grep ":$PORT " | awk '{print $7}' | cut -d/ -f1 || true)
  if [ -n "$PIDS" ]; then
    echo "$PIDS" | xargs kill -9 2>/dev/null || true
    sleep 1
  fi
fi
echo "  Port $PORT is free"

# ── 5. Write proxy.py inline ─────────────────
echo "Writing proxy..."
cat > "$PROXY_FILE" << 'PROXY_EOF'
from http.server import SimpleHTTPRequestHandler, HTTPServer
import urllib.request
import urllib.error

OLLAMA_BASE = "http://localhost:11434"

class Handler(SimpleHTTPRequestHandler):
    def log_message(self, format, *args):
        pass  # suppress request logs for clean output

    def end_headers(self):
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        super().end_headers()

    def do_OPTIONS(self):
        self.send_response(204)
        self.end_headers()

    def _proxy(self, method):
        path = self.path
        # convenience alias
        if path == "/ollama":
            path = "/api/generate"
        if not path.startswith("/api/"):
            self.send_response(404)
            self.end_headers()
            return

        body = None
        headers = {}
        if method in ("POST", "PUT", "PATCH"):
            length = int(self.headers.get("Content-Length", 0))
            body = self.rfile.read(length)
            headers["Content-Type"] = self.headers.get("Content-Type", "application/json")

        req = urllib.request.Request(
            OLLAMA_BASE + path,
            data=body,
            headers=headers,
            method=method,
        )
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
            self.end_headers()

if __name__ == "__main__":
    server = HTTPServer(("localhost", 11434 - 11434 + 8080), Handler)
    print(f"Proxy running on http://localhost:8080")
    server.serve_forever()
PROXY_EOF

# Fix the port line (heredoc workaround for variable in string)
sed -i 's/11434 - 11434 + 8080/8080/' "$PROXY_FILE"
echo "  proxy.py written"

# ── 6. Start proxy in background ────────────
echo "Starting proxy..."
python "$PROXY_FILE" > "$PROXY_LOG" 2>&1 &
PROXY_PID=$!

# Wait up to 5 seconds for proxy to be ready
READY=0
for i in 1 2 3 4 5; do
  sleep 1
  if curl -fsS "http://localhost:$PORT/" >/dev/null 2>&1; then
    READY=1
    break
  fi
done

if [ $READY -eq 0 ]; then
  echo ""
  echo "ERROR: Proxy did not start correctly."
  echo "Log output:"
  cat "$PROXY_LOG"
  kill $PROXY_PID 2>/dev/null || true
  exit 1
fi
echo "  Proxy OK (PID: $PROXY_PID)"

# ── 7. Verify Ollama reachable via proxy ────
echo "Verifying Ollama via proxy..."
if curl -fsS "http://localhost:$PORT/api/tags" >/dev/null 2>&1; then
  echo "  Ollama reachable via proxy OK"
else
  echo "  WARNING: /api/tags not reachable via proxy — chat may not work"
fi

# ── 8. Open browser ─────────────────────────
echo "Opening browser..."
if command -v powershell.exe >/dev/null 2>&1; then
  powershell.exe -NoProfile -Command "Start-Process '$APP_URL'" >/dev/null 2>&1 || true
elif command -v cmd.exe >/dev/null 2>&1; then
  cmd.exe /c start "$APP_URL" >/dev/null 2>&1 || true
elif command -v xdg-open >/dev/null 2>&1; then
  xdg-open "$APP_URL" >/dev/null 2>&1 || true
elif command -v open >/dev/null 2>&1; then
  open "$APP_URL" || true
fi

# ── 9. Done ─────────────────────────────────
echo ""
echo "  ✓ Rishi TodoList is running"
echo "  URL:       $APP_URL"
echo "  Proxy PID: $PROXY_PID"
echo "  Log:       $PROXY_LOG"
echo ""
echo "  To stop:   kill $PROXY_PID"
echo "  Press Ctrl+C to stop proxy and exit"
echo ""

# Keep script alive so Ctrl+C cleanly kills the proxy
trap "echo ''; echo 'Stopping proxy...'; kill $PROXY_PID 2>/dev/null; exit 0" INT TERM
wait $PROXY_PID
