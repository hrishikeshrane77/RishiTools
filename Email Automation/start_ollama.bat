@echo off
REM Starts Ollama with parallel request handling in a separate minimized window.
REM Returns control to this terminal immediately.

set OLLAMA_NUM_PARALLEL=10
set OLLAMA_KEEP_ALIVE=15m

REM Kill any existing Ollama process so the new env vars take effect
taskkill /IM ollama.exe /F >nul 2>&1

REM Launch in new minimized window
start "Ollama Server" /min cmd /c "set OLLAMA_NUM_PARALLEL=10 && set OLLAMA_KEEP_ALIVE=15m && ollama serve"

echo Ollama launched in background with OLLAMA_NUM_PARALLEL=10.
echo You can close this window. Check the minimized "Ollama Server" window in your taskbar to stop it.
timeout /t 2 >nul
