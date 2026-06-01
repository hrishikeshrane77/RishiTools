@echo off
REM Wrapper for scheduled-task runs. Logs each run to logs\triage_YYYY-MM-DD.log
REM so failures are debuggable after the fact. Stays silent on success.

setlocal
cd /d "%~dp0"

if not exist logs mkdir logs

REM Local date as YYYY-MM-DD (locale-independent via PowerShell helper).
for /f "delims=" %%d in ('powershell -NoProfile -Command "Get-Date -Format yyyy-MM-dd"') do set STAMP=%%d
set LOG=logs\triage_%STAMP%.log

echo. >> "%LOG%"
echo ==================================================================== >> "%LOG%"
echo  inbox_triage.py scheduled run @ %DATE% %TIME% >> "%LOG%"
echo ==================================================================== >> "%LOG%"

REM Use the python on PATH. If you've pinned a venv, replace `python` below
REM with the full path to that interpreter (e.g. C:\Python313\python.exe).
python inbox_triage.py >> "%LOG%" 2>&1
set RC=%ERRORLEVEL%

echo. >> "%LOG%"
echo  exit code: %RC% @ %DATE% %TIME% >> "%LOG%"
exit /b %RC%
