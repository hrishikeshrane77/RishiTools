# Rishi TodoList - clean start
# Usage: powershell -ExecutionPolicy Bypass -File .\start.ps1

$TOOLS_DIR  = "C:\Hrishi\RishiTools\TodoList"
$HTML_FILE  = "RishiTodoList.html"
$PROXY_FILE = "proxy.py"
$PORT       = 8080
$APP_URL    = "http://localhost:$PORT/$HTML_FILE"

Set-Location $TOOLS_DIR

# 1. Kill anything on port 8080
Write-Host "Clearing port $PORT..." -ForegroundColor Cyan
$netlines = netstat -ano | Select-String ":$PORT "
foreach ($netline in $netlines) {
    $parts = ($netline.ToString() -replace '\s+', ' ').Trim() -split ' '
    $pidVal = $parts[-1]
    if ($pidVal -match '^\d+$' -and $pidVal -ne '0') {
        $p = Get-Process -Id $pidVal -ErrorAction SilentlyContinue
        if ($p) {
            Write-Host "  Killing PID $pidVal ($($p.Name))" -ForegroundColor Yellow
            Stop-Process -Id $pidVal -Force -ErrorAction SilentlyContinue
        }
    }
}

# 2. Kill leftover Python processes
Write-Host "Killing leftover Python..." -ForegroundColor Cyan
Get-Process -Name "python","python3" -ErrorAction SilentlyContinue | ForEach-Object {
    Stop-Process -Id $_.Id -Force -ErrorAction SilentlyContinue
}
Start-Sleep -Seconds 2

# 3. Check Ollama is running
Write-Host "Checking Ollama..." -ForegroundColor Cyan
$ollamaOk = $false
try {
    $null = Invoke-WebRequest -Uri "http://localhost:11434/api/tags" -UseBasicParsing -TimeoutSec 5
    $ollamaOk = $true
} catch {
    $ollamaOk = $false
}
if (-not $ollamaOk) {
    Write-Host "  ERROR: Ollama not running. Open a terminal and run: ollama serve" -ForegroundColor Red
    exit 1
}
Write-Host "  Ollama OK" -ForegroundColor Green

# 4. Write proxy.py using individual lines to avoid heredoc parse issues
Write-Host "Writing proxy.py..." -ForegroundColor Cyan
$py = New-Object System.Collections.Generic.List[string]
$py.Add('from http.server import SimpleHTTPRequestHandler, HTTPServer')
$py.Add('import urllib.request, urllib.error')
$py.Add('')
$py.Add('OLLAMA_BASE = "http://localhost:11434"')
$py.Add('PORT = 8080')
$py.Add('')
$py.Add('class Handler(SimpleHTTPRequestHandler):')
$py.Add('    def log_message(self, format, *args):')
$py.Add('        print(f"[proxy] {self.command} {self.path}", flush=True)')
$py.Add('')
$py.Add('    def end_headers(self):')
$py.Add('        self.send_header("Access-Control-Allow-Origin", "*")')
$py.Add('        self.send_header("Access-Control-Allow-Headers", "Content-Type")')
$py.Add('        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")')
$py.Add('        super().end_headers()')
$py.Add('')
$py.Add('    def do_OPTIONS(self):')
$py.Add('        self.send_response(204)')
$py.Add('        self.end_headers()')
$py.Add('')
$py.Add('    def _proxy(self, method):')
$py.Add('        path = self.path.split("?")[0]')
$py.Add('        if path in ("/ollama", "/ollama/"):')
$py.Add('            path = "/api/generate"')
$py.Add('        if not path.startswith("/api/"):')
$py.Add('            self.send_response(404)')
$py.Add('            self.send_header("Content-Type", "text/plain")')
$py.Add('            self.end_headers()')
$py.Add('            self.wfile.write(b"Not an API path")')
$py.Add('            return')
$py.Add('        target = OLLAMA_BASE + path')
$py.Add('        print(f"[proxy] -> {target}", flush=True)')
$py.Add('        body = None')
$py.Add('        headers = {}')
$py.Add('        if method in ("POST", "PUT", "PATCH"):')
$py.Add('            length = int(self.headers.get("Content-Length", 0))')
$py.Add('            body = self.rfile.read(length) if length else b""')
$py.Add('            headers["Content-Type"] = self.headers.get("Content-Type", "application/json")')
$py.Add('        req = urllib.request.Request(target, data=body, headers=headers, method=method)')
$py.Add('        try:')
$py.Add('            with urllib.request.urlopen(req, timeout=60) as resp:')
$py.Add('                data = resp.read()')
$py.Add('                self.send_response(resp.status)')
$py.Add('                self.send_header("Content-Type", resp.headers.get("Content-Type", "application/json"))')
$py.Add('                self.end_headers()')
$py.Add('                self.wfile.write(data)')
$py.Add('        except urllib.error.HTTPError as e:')
$py.Add('            self.send_response(e.code)')
$py.Add('            self.send_header("Content-Type", "text/plain")')
$py.Add('            self.end_headers()')
$py.Add('            self.wfile.write(e.read())')
$py.Add('        except Exception as e:')
$py.Add('            print(f"[proxy] ERROR: {e}", flush=True)')
$py.Add('            self.send_response(500)')
$py.Add('            self.send_header("Content-Type", "text/plain")')
$py.Add('            self.end_headers()')
$py.Add('            self.wfile.write(str(e).encode())')
$py.Add('')
$py.Add('    def do_GET(self):')
$py.Add('        if self.path.startswith("/api/"):')
$py.Add('            self._proxy("GET")')
$py.Add('        else:')
$py.Add('            super().do_GET()')
$py.Add('')
$py.Add('    def do_POST(self):')
$py.Add('        if self.path == "/ollama" or self.path.startswith("/api/"):')
$py.Add('            self._proxy("POST")')
$py.Add('        else:')
$py.Add('            self.send_response(404)')
$py.Add('            self.send_header("Content-Type", "text/plain")')
$py.Add('            self.end_headers()')
$py.Add('            self.wfile.write(b"Not found")')
$py.Add('')
$py.Add('if __name__ == "__main__":')
$py.Add('    print(f"[proxy] Running on http://localhost:{PORT}", flush=True)')
$py.Add('    print(f"[proxy] Forwarding /api/* -> {OLLAMA_BASE}", flush=True)')
$py.Add('    server = HTTPServer(("localhost", PORT), Handler)')
$py.Add('    server.serve_forever()')

[System.IO.File]::WriteAllLines(
    "$TOOLS_DIR\$PROXY_FILE",
    $py.ToArray(),
    [System.Text.UTF8Encoding]::new($false)
)
Write-Host "  proxy.py written" -ForegroundColor Green

# 5. Start proxy in its own visible window
Write-Host "Starting proxy..." -ForegroundColor Cyan
$proc = Start-Process -FilePath "python" -ArgumentList $PROXY_FILE `
    -WorkingDirectory $TOOLS_DIR -PassThru -WindowStyle Normal
Write-Host "  Proxy PID: $($proc.Id)" -ForegroundColor Green

# 6. Wait up to 10 seconds for proxy to respond
Write-Host "Waiting for proxy..." -ForegroundColor Cyan
$ready = $false
for ($i = 1; $i -le 10; $i++) {
    Start-Sleep -Seconds 1
    try {
        $null = Invoke-WebRequest -Uri "http://localhost:$PORT/" -UseBasicParsing -TimeoutSec 2
        $ready = $true
        break
    } catch {
        Write-Host "  ...attempt $i/10"
    }
}
if (-not $ready) {
    Write-Host "  ERROR: Proxy did not start. Check the proxy window for errors." -ForegroundColor Red
    exit 1
}
Write-Host "  Proxy ready" -ForegroundColor Green

# 7. Verify /api/tags works through proxy
Write-Host "Verifying /api/tags via proxy..." -ForegroundColor Cyan
$apiOk = $false
try {
    $null = Invoke-WebRequest -Uri "http://localhost:$PORT/api/tags" -UseBasicParsing -TimeoutSec 5
    $apiOk = $true
} catch {
    $apiOk = $false
}
if ($apiOk) {
    Write-Host "  /api/tags OK - Test Connection will work in the app" -ForegroundColor Green
} else {
    Write-Host "  WARNING: /api/tags not reachable via proxy" -ForegroundColor Yellow
}

# 8. Open browser
Write-Host "Opening browser..." -ForegroundColor Cyan
Start-Process $APP_URL

# 9. Done
Write-Host ""
Write-Host "  Done! Rishi TodoList is running." -ForegroundColor Green
Write-Host "  URL:       $APP_URL"
Write-Host "  Proxy PID: $($proc.Id)"
Write-Host "  To stop:   Stop-Process -Id $($proc.Id)"
Write-Host ""
