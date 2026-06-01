# Rishi TodoList - clean start
# Usage: powershell -ExecutionPolicy Bypass -File .\start.ps1

$TOOLS_DIR  = "C:\Hrishi\RishiTools\TodoList"
$HTML_FILE  = "RishiTodoList-v3.html"
$PROXY_FILE = "proxy.py"
$TASKS_FILE = "tasks.json"
$PORT       = 8080
$APP_URL    = "http://localhost:$PORT/$HTML_FILE"
$RETENTION_DAYS = 30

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

# 3. Daily backup of tasks.json before anything else can touch it
Write-Host "Daily backup check..." -ForegroundColor Cyan
$today = (Get-Date).ToString("yyyy-MM-dd")
$backupName = "tasks-$today.json"
$backupPath = Join-Path $TOOLS_DIR $backupName
$tasksPath  = Join-Path $TOOLS_DIR $TASKS_FILE
if (Test-Path $tasksPath) {
    if (-not (Test-Path $backupPath)) {
        Copy-Item -LiteralPath $tasksPath -Destination $backupPath -Force
        Write-Host "  Created $backupName" -ForegroundColor Green
    } else {
        Write-Host "  $backupName already exists" -ForegroundColor Gray
    }
    $cutoff = (Get-Date).AddDays(-$RETENTION_DAYS).Date
    Get-ChildItem -Path $TOOLS_DIR -Filter "tasks-*.json" -File | ForEach-Object {
        if ($_.Name -match '^tasks-(\d{4}-\d{2}-\d{2})\.json$') {
            try {
                $d = [datetime]::ParseExact($matches[1], "yyyy-MM-dd", $null)
                if ($d -lt $cutoff) {
                    Remove-Item -LiteralPath $_.FullName -Force
                    Write-Host "  Pruned $($_.Name)" -ForegroundColor DarkGray
                }
            } catch {}
        }
    }
} else {
    Write-Host "  tasks.json not found yet -- backup will start once it exists" -ForegroundColor Gray
}

# 4. Check Ollama is running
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

# 5. Write proxy.py from literal here-string (no escaping headaches)
Write-Host "Writing proxy.py..." -ForegroundColor Cyan
$pyContent = @'
from http.server import SimpleHTTPRequestHandler, HTTPServer
import urllib.request, urllib.error
import os, shutil, threading, time, datetime, json, csv

OLLAMA_BASE = "http://localhost:11434"
PORT = 8080
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TASKS_FILE = os.path.join(BASE_DIR, "tasks.json")
AUDIT_FILE = os.path.join(BASE_DIR, "tasks-audit.csv")
AUDIT_HEADER = ["LoggedAt", "Event", "TaskID", "Text", "Category", "AddedAt", "CompletedAt"]
RETENTION_DAYS = 30

def backup_path(date_str=None):
    d = date_str or datetime.date.today().isoformat()
    return os.path.join(BASE_DIR, f"tasks-{d}.json")

def ensure_daily_backup():
    try:
        if not os.path.exists(TASKS_FILE):
            return
        bp = backup_path()
        if not os.path.exists(bp):
            shutil.copy2(TASKS_FILE, bp)
            print(f"[backup] created {bp}", flush=True)
    except Exception as e:
        print(f"[backup] ERROR: {e}", flush=True)

def prune_old_backups():
    try:
        cutoff = datetime.date.today() - datetime.timedelta(days=RETENTION_DAYS)
        for name in os.listdir(BASE_DIR):
            if not (name.startswith("tasks-") and name.endswith(".json")):
                continue
            stem = name[len("tasks-"):-len(".json")]
            try:
                d = datetime.date.fromisoformat(stem)
            except ValueError:
                continue
            if d < cutoff:
                try:
                    os.remove(os.path.join(BASE_DIR, name))
                    print(f"[backup] pruned {name}", flush=True)
                except Exception as e:
                    print(f"[backup] prune ERROR {name}: {e}", flush=True)
    except Exception as e:
        print(f"[backup] prune ERROR: {e}", flush=True)

def backup_loop():
    while True:
        ensure_daily_backup()
        prune_old_backups()
        time.sleep(3600)

def _is_done(task):
    if not isinstance(task, dict):
        return False
    if str(task.get("status", "")).lower() == "done":
        return True
    if str(task.get("category", "")).lower() == "done":
        return True
    return False

def _load_tasks_file(path):
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        items = data.get("tasks", data) if isinstance(data, dict) else data
        if not isinstance(items, list):
            return {}
        out = {}
        for t in items:
            if isinstance(t, dict) and t.get("id"):
                out[t["id"]] = t
        return out
    except Exception:
        return {}

def _load_audit_keys():
    added, completed = set(), set()
    if not os.path.exists(AUDIT_FILE):
        return added, completed
    try:
        with open(AUDIT_FILE, "r", encoding="utf-8", newline="") as f:
            reader = csv.DictReader(f)
            for row in reader:
                evt = (row.get("Event") or "").lower()
                tid = row.get("TaskID") or ""
                if evt == "added" and tid:
                    added.add(tid)
                elif evt == "completed" and tid:
                    completed.add((tid, row.get("CompletedAt") or ""))
    except Exception as e:
        print(f"[audit] read WARN: {e}", flush=True)
    return added, completed

def _append_audit(rows):
    if not rows:
        return
    new_file = not os.path.exists(AUDIT_FILE)
    try:
        with open(AUDIT_FILE, "a", encoding="utf-8", newline="") as f:
            w = csv.writer(f)
            if new_file:
                w.writerow(AUDIT_HEADER)
            for r in rows:
                w.writerow(r)
        print(f"[audit] appended {len(rows)} row(s) to {os.path.basename(AUDIT_FILE)}", flush=True)
    except Exception as e:
        print(f"[audit] write ERROR: {e}", flush=True)

def log_audit_events(prev_map, new_map):
    try:
        added_seen, completed_seen = _load_audit_keys()
        now = datetime.datetime.now().isoformat(timespec="seconds")
        rows = []
        for tid, t in new_map.items():
            text = t.get("text", "")
            category = t.get("category", "")
            created_at = t.get("createdAt", "")
            completed_at = t.get("completedAt", "")
            prev = prev_map.get(tid)
            if prev is None and tid not in added_seen:
                rows.append([now, "added", tid, text, category, created_at, ""])
                added_seen.add(tid)
            if _is_done(t):
                key = (tid, completed_at)
                was_done = prev is not None and _is_done(prev)
                prev_completed = (prev or {}).get("completedAt", "")
                if key not in completed_seen and (not was_done or prev_completed != completed_at):
                    rows.append([now, "completed", tid, text, category, created_at, completed_at])
                    completed_seen.add(key)
        _append_audit(rows)
    except Exception as e:
        print(f"[audit] diff ERROR: {e}", flush=True)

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

    def _save_tasks(self):
        try:
            length = int(self.headers.get("Content-Length", 0))
            body = self.rfile.read(length) if length else b""
            try:
                parsed = json.loads(body.decode("utf-8"))
            except Exception as e:
                self.send_response(400)
                self.send_header("Content-Type", "text/plain")
                self.end_headers()
                self.wfile.write(f"Invalid JSON: {e}".encode())
                return
            prev_map = _load_tasks_file(TASKS_FILE)
            tmp = TASKS_FILE + ".tmp"
            with open(tmp, "wb") as f:
                f.write(body)
            if os.path.exists(TASKS_FILE):
                try:
                    prev = os.path.join(BASE_DIR, "tasks.prev.json")
                    shutil.copy2(TASKS_FILE, prev)
                except Exception as e:
                    print(f"[save] prev-rotate WARN: {e}", flush=True)
            os.replace(tmp, TASKS_FILE)
            ensure_daily_backup()
            new_items = parsed.get("tasks", parsed) if isinstance(parsed, dict) else parsed
            new_map = {}
            if isinstance(new_items, list):
                for t in new_items:
                    if isinstance(t, dict) and t.get("id"):
                        new_map[t["id"]] = t
            log_audit_events(prev_map, new_map)
            self.send_response(200)
            self.send_header("Content-Type", "application/json")
            self.end_headers()
            self.wfile.write(b'{"ok":true}')
            print(f"[save] tasks.json ({len(body)} bytes)", flush=True)
        except Exception as e:
            print(f"[save] ERROR: {e}", flush=True)
            self.send_response(500)
            self.send_header("Content-Type", "text/plain")
            self.end_headers()
            self.wfile.write(str(e).encode())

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
        if self.path == "/audit":
            try:
                if os.path.exists(AUDIT_FILE):
                    with open(AUDIT_FILE, "rb") as f:
                        data = f.read()
                else:
                    data = (",".join(AUDIT_HEADER) + "\n").encode()
                self.send_response(200)
                self.send_header("Content-Type", "text/csv; charset=utf-8")
                self.send_header("Cache-Control", "no-store")
                self.end_headers()
                self.wfile.write(data)
            except Exception as e:
                print(f"[audit] serve ERROR: {e}", flush=True)
                self.send_response(500)
                self.send_header("Content-Type", "text/plain")
                self.end_headers()
                self.wfile.write(str(e).encode())
            return
        if self.path.startswith("/api/"):
            self._proxy("GET")
        else:
            super().do_GET()

    def do_POST(self):
        if self.path == "/save":
            self._save_tasks()
            return
        if self.path == "/audit/snapshot":
            self._snapshot_audit()
            return
        if self.path == "/ollama" or self.path.startswith("/api/"):
            self._proxy("POST")
            return
        self.send_response(404)
        self.send_header("Content-Type", "text/plain")
        self.end_headers()
        self.wfile.write(b"Not found")

    def _snapshot_audit(self):
        try:
            if not os.path.exists(AUDIT_FILE):
                self.send_response(200)
                self.send_header("Content-Type", "application/json")
                self.end_headers()
                self.wfile.write(b'{"ok":true,"rotated":false,"reason":"no audit file"}')
                return
            ts = datetime.datetime.now().strftime("%Y-%m-%dT%H-%M-%S")
            snap_name = f"tasks-audit-{ts}.csv"
            snap_path = os.path.join(BASE_DIR, snap_name)
            shutil.move(AUDIT_FILE, snap_path)
            with open(AUDIT_FILE, "w", encoding="utf-8", newline="") as f:
                w = csv.writer(f)
                w.writerow(AUDIT_HEADER)
            print(f"[audit] snapshotted to {snap_name}", flush=True)
            self.send_response(200)
            self.send_header("Content-Type", "application/json")
            self.end_headers()
            self.wfile.write(json.dumps({"ok": True, "rotated": True, "snapshot": snap_name}).encode())
        except Exception as e:
            print(f"[audit] snapshot ERROR: {e}", flush=True)
            self.send_response(500)
            self.send_header("Content-Type", "text/plain")
            self.end_headers()
            self.wfile.write(str(e).encode())

if __name__ == "__main__":
    print(f"[proxy] Running on http://localhost:{PORT}", flush=True)
    print(f"[proxy] Forwarding /api/* -> {OLLAMA_BASE}", flush=True)
    print(f"[proxy] Save endpoint POST /save -> {TASKS_FILE}", flush=True)
    ensure_daily_backup()
    prune_old_backups()
    threading.Thread(target=backup_loop, daemon=True).start()
    server = HTTPServer(("localhost", PORT), Handler)
    server.serve_forever()
'@

[System.IO.File]::WriteAllText(
    "$TOOLS_DIR\$PROXY_FILE",
    $pyContent,
    [System.Text.UTF8Encoding]::new($false)
)
Write-Host "  proxy.py written" -ForegroundColor Green

# 6. Start proxy in its own visible window
Write-Host "Starting proxy..." -ForegroundColor Cyan
$pythonCmd = Get-Command python -ErrorAction SilentlyContinue
if (-not $pythonCmd) {
    Write-Host "  ERROR: python not on PATH in this shell. Install Python or fix PATH." -ForegroundColor Red
    exit 1
}
$pythonExe = $pythonCmd.Source
Write-Host "  Using interpreter: $pythonExe" -ForegroundColor Gray
$proc = Start-Process -FilePath $pythonExe -ArgumentList $PROXY_FILE `
    -WorkingDirectory $TOOLS_DIR -PassThru -WindowStyle Normal
Write-Host "  Proxy PID: $($proc.Id)" -ForegroundColor Green

# 7. Wait up to 10 seconds for proxy to respond
Write-Host "Waiting for proxy..." -ForegroundColor Cyan
$ready = $false
for ($i = 1; $i -le 10; $i++) {
    Start-Sleep -Seconds 1
    try {
        $null = Invoke-WebRequest -Uri "http://127.0.0.1:$PORT/" -UseBasicParsing -TimeoutSec 2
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

# 8. Verify /api/tags works through proxy
Write-Host "Verifying /api/tags via proxy..." -ForegroundColor Cyan
$apiOk = $false
try {
    $null = Invoke-WebRequest -Uri "http://127.0.0.1:$PORT/api/tags" -UseBasicParsing -TimeoutSec 5
    $apiOk = $true
} catch {
    $apiOk = $false
}
if ($apiOk) {
    Write-Host "  /api/tags OK - Test Connection will work in the app" -ForegroundColor Green
} else {
    Write-Host "  WARNING: /api/tags not reachable via proxy" -ForegroundColor Yellow
}

# 9. Open browser
Write-Host "Opening browser..." -ForegroundColor Cyan
Start-Process $APP_URL

# 10. Done
Write-Host ""
Write-Host "  Done! Rishi TodoList is running." -ForegroundColor Green
Write-Host "  URL:       $APP_URL"
Write-Host "  Proxy PID: $($proc.Id)"
Write-Host "  To stop:   Stop-Process -Id $($proc.Id)"
Write-Host ""
