# setup_schedule.ps1
# Registers a Windows Scheduled Task that runs run_triage.bat at 10:00 PM
# local time every day. Designed for a laptop:
#   - runs on battery OR AC (DontStopOnBattery)
#   - does NOT wake the laptop if it's asleep / off
#   - skips silently if the user is not logged on at trigger time
#   - missed runs (laptop was off) are picked up within 1 hour of next login
#
# Assumptions:
#   * System time zone is Central Time (so 10:00 PM local = 10 PM CST/CDT).
#     Verify with `Get-TimeZone`. If it's UTC, change $StartTime accordingly.
#
# Usage:
#   Right-click PowerShell -> Run as Administrator (one-time setup)
#   cd "C:\Hrishi\RishiTools\Email Automation"
#   .\setup_schedule.ps1
#
# Re-run anytime to overwrite the existing trigger.
# To remove:    Unregister-ScheduledTask -TaskName "InboxTriageDaily" -Confirm:$false
# To inspect:   Get-ScheduledTask -TaskName "InboxTriageDaily" | fl *
# To test now:  Start-ScheduledTask -TaskName "InboxTriageDaily"

$ErrorActionPreference = "Stop"

$TaskName   = "InboxTriageDaily"
$ScriptDir  = "C:\Hrishi\RishiTools\Email Automation"
$BatPath    = Join-Path $ScriptDir "run_triage.bat"
$StartTime  = "22:00"        # 10:00 PM local time

if (-not (Test-Path $BatPath)) {
    Write-Error "Expected wrapper not found at $BatPath. Aborting."
    exit 1
}

# Time-zone sanity check.
$tz = (Get-TimeZone).Id
Write-Host "Current system time zone: $tz" -ForegroundColor Cyan
if ($tz -notmatch "Central|Chicago") {
    Write-Warning "System time zone is '$tz', not Central. The task will trigger at $StartTime LOCAL TIME on this machine."
    Write-Warning "If you want 10pm CST specifically, change Windows time zone, or adjust `$StartTime in this script."
}

# Action: run the wrapper .bat. Working directory keeps relative paths sane.
$Action = New-ScheduledTaskAction -Execute $BatPath -WorkingDirectory $ScriptDir

# Trigger: daily at local 10:00 PM.
$Trigger = New-ScheduledTaskTrigger -Daily -At $StartTime

# Settings: laptop-friendly.
$Settings = New-ScheduledTaskSettingsSet `
    -AllowStartIfOnBatteries `
    -DontStopIfGoingOnBatteries `
    -StartWhenAvailable `
    -ExecutionTimeLimit (New-TimeSpan -Hours 2) `
    -MultipleInstances IgnoreNew

# Principal: run as the logged-on interactive user; only fire when logged on.
$Principal = New-ScheduledTaskPrincipal `
    -UserId  $env:USERNAME `
    -LogonType Interactive `
    -RunLevel Limited

# Register (overwrites if exists).
if (Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue) {
    Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false
}
Register-ScheduledTask -TaskName $TaskName `
    -Action $Action -Trigger $Trigger -Settings $Settings -Principal $Principal `
    -Description "Run inbox_triage.py daily at 10pm local. Skips if laptop off; resumes when available." | Out-Null

Write-Host ""
Write-Host "Registered scheduled task '$TaskName'." -ForegroundColor Green
Write-Host "  Trigger:     daily at $StartTime LOCAL TIME ($tz)"
Write-Host "  Script:      $BatPath"
Write-Host "  Logs:        $ScriptDir\logs\triage_YYYY-MM-DD.log"
Write-Host ""
Write-Host "Test it now:   Start-ScheduledTask -TaskName $TaskName"
Write-Host "Inspect:       Get-ScheduledTask -TaskName $TaskName | fl *"
Write-Host "Remove:        Unregister-ScheduledTask -TaskName $TaskName -Confirm:`$false"
