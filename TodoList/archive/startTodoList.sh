#!/usr/bin/env bash
set -euo pipefail

# Update this if your folder moves.
TOOLS_DIR="/c/Hrishi/RishiTools/TodoList"
HTML_FILE="RishiTodoList.html"
PROXY_FILE="proxy.py"
OLLAMA_URL="http://localhost:11434/api/version"
APP_URL="http://localhost:8080/TodoList/${HTML_FILE}"

cd "$TOOLS_DIR"

if [ ! -f "$PROXY_FILE" ]; then
  echo "Missing $PROXY_FILE in $TOOLS_DIR"
  exit 1
fi

if [ ! -f "$HTML_FILE" ]; then
  echo "Missing $HTML_FILE in $TOOLS_DIR"
  exit 1
fi

echo "Checking Ollama..."
if ! curl -fsS "$OLLAMA_URL" >/dev/null; then
  echo "Ollama is not responding at $OLLAMA_URL"
  echo "Start Ollama first, then run this script again."
  exit 1
fi

# Kill anything already using port 8080, if lsof is available.
if command -v lsof >/dev/null 2>&1; then
  pids=$(lsof -ti tcp:8080 || true)
  if [ -n "$pids" ]; then
    echo "Stopping existing process on port 8080..."
    kill $pids || true
    sleep 1
  fi
fi

echo "Starting proxy..."
python "$PROXY_FILE" >/tmp/triage-proxy.log 2>&1 &
PROXY_PID=$!
sleep 2

if ! curl -fsS http://localhost:8080/ >/dev/null; then
  echo "Proxy did not start correctly."
  echo "Check log: /tmp/triage-proxy.log"
  exit 1
fi

echo "Opening app..."
if command -v powershell.exe >/dev/null 2>&1; then
  powershell.exe -NoProfile -Command "Start-Process '$APP_URL'" >/dev/null 2>&1 || true
elif command -v cmd.exe >/dev/null 2>&1; then
  cmd.exe /c start "$APP_URL" >/dev/null 2>&1 || true
fi

echo "Triage app is running."
echo "URL: $APP_URL"
echo "Proxy PID: $PROXY_PID"
echo "Proxy log: /tmp/triage-proxy.log"
