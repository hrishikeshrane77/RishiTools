# =============================================================================
# Quick commit + push for C:\Hrishi\RishiTools
#
# Usage (from PowerShell):
#   cd C:\Hrishi\RishiTools
#   .\commit.ps1                          # uses auto-generated message
#   .\commit.ps1 "fixed timezone bug"     # custom message
#
# If PowerShell blocks the script:
#   powershell -ExecutionPolicy Bypass -File .\commit.ps1 "your message"
# =============================================================================

param(
    [string]$Message = ""
)

$ErrorActionPreference = "Stop"
$RepoRoot = "C:\Hrishi\RishiTools"

Set-Location $RepoRoot

# Verify we're in a git repo
if (-not (Test-Path ".git")) {
    Write-Host "ERROR: $RepoRoot is not a git repo yet."
    Write-Host "Run setup_github.ps1 first."
    exit 1
}

# Show what's about to be committed
Write-Host "Changes:"
git status --short
Write-Host ""

# Stage everything
git add -A

# Anything actually staged?
$staged = git diff --cached --name-only
if ([string]::IsNullOrEmpty($staged)) {
    Write-Host "Nothing to commit. Working tree clean."
    exit 0
}

# Auto-generate message if none provided
if ([string]::IsNullOrEmpty($Message)) {
    $stamp   = Get-Date -Format "yyyy-MM-dd HH:mm"
    $count   = ($staged | Measure-Object -Line).Lines
    $Message = "Update $stamp ($count file(s))"
}

Write-Host "Commit message: $Message"
Write-Host ""

git commit -m $Message
if ($LASTEXITCODE -ne 0) {
    Write-Host "Commit failed."
    exit 1
}

Write-Host ""
Write-Host "Pushing to origin..."
git push
if ($LASTEXITCODE -ne 0) {
    Write-Host ""
    Write-Host "Push failed. The commit is saved locally."
    Write-Host "Likely causes:"
    Write-Host "  - Auth: clear cached creds with"
    Write-Host "      cmdkey /delete:LegacyGeneric:target=git:https://github.com"
    Write-Host "    and rerun (username=hrishikeshrane77, password=<PAT>)"
    Write-Host "  - Behind remote: run  git pull --rebase  then rerun this script"
    exit 1
}

Write-Host ""
Write-Host "DONE. Pushed to GitHub."
git log --oneline -1
