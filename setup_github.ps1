# =============================================================================
# Setup C:\Hrishi\RishiTools as a git repo and push to GitHub.
# Repo: https://github.com/hrishikeshrane77/RishiTools.git
#
# Usage (from PowerShell):
#   cd C:\Hrishi\RishiTools
#   powershell -ExecutionPolicy Bypass -File .\setup_github.ps1
# =============================================================================

$ErrorActionPreference = "Stop"
$RepoUrl   = "https://github.com/hrishikeshrane77/RishiTools.git"
$RepoRoot  = "C:\Hrishi\RishiTools"
$UserName  = "Rishi Rane"
$UserEmail = "hrishi.rane@gehealthcare.com"

# --- 1. Check git is installed ----------------------------------------------
try {
    $gitVersion = git --version
    Write-Host "git found: $gitVersion"
} catch {
    Write-Host "ERROR: git not installed."
    Write-Host "Install from https://git-scm.com/download/win then rerun."
    exit 1
}

# --- 2. Check GitHub CLI (recommended for auth) -----------------------------
$ghInstalled = $false
try {
    gh --version | Out-Null
    $ghInstalled = $true
    Write-Host "gh CLI found."
} catch {
    Write-Host "gh CLI not found (optional but recommended for easy auth)."
    Write-Host "Install: winget install --id GitHub.cli"
}

# --- 3. Go to repo root -----------------------------------------------------
if (-not (Test-Path $RepoRoot)) {
    Write-Host "ERROR: $RepoRoot does not exist."
    exit 1
}
Set-Location $RepoRoot
Write-Host "Working in: $(Get-Location)"

# --- 4. Write .gitignore at the root ----------------------------------------
$gitignore = @"
# Python
__pycache__/
*.pyc
*.pyo
*.pyd

# Virtual envs
venv/
env/
.venv/

# Run artifacts (regenerated each run)
**/logs/
**/digests/
**/recommendations/

# Caches
**/action_cache.json
**/processed_ids.json
**/sent_index_cache.json
**/team_action_cache.json
**/__pycache__/

# Generated outputs
*.xlsx
**/run_*.xlsx
**/triage_*.log
**/file_to_archive_*.log
**/unmapped_log.csv
**/triage_log.csv
**/attachments_manifest.csv

# Local secrets / context (uncomment if these contain confidential info)
# **/CONTEXT.md
# **/*.local

# OS / editor
.DS_Store
Thumbs.db
*.swp
*~
.vscode/
.idea/

# Attachments folder
**/Attachments/
"@
Set-Content -Path ".gitignore" -Value $gitignore -Encoding UTF8
Write-Host "Wrote .gitignore"

# --- 5. Init git if needed --------------------------------------------------
if (-not (Test-Path ".git")) {
    git init -b main
    Write-Host "Initialized empty git repo on branch 'main'."
} else {
    Write-Host ".git already exists - reusing."
    git branch -M main 2>$null
}

git config user.name  $UserName
git config user.email $UserEmail

# --- 6. Add remote (or update if it already points elsewhere) ---------------
$existingRemote = ""
try { $existingRemote = git remote get-url origin 2>$null } catch {}
if ([string]::IsNullOrEmpty($existingRemote)) {
    git remote add origin $RepoUrl
    Write-Host "Added remote origin -> $RepoUrl"
} elseif ($existingRemote -ne $RepoUrl) {
    git remote set-url origin $RepoUrl
    Write-Host "Updated remote origin -> $RepoUrl"
} else {
    Write-Host "Remote origin already set correctly."
}

# --- 7. Stage + commit ------------------------------------------------------
git add .
$staged = git diff --cached --name-only
if ([string]::IsNullOrEmpty($staged)) {
    Write-Host "Nothing to commit."
} else {
    $fileCount = ($staged | Measure-Object -Line).Lines
    Write-Host "Staging $fileCount file(s)."
    git commit -m "Initial commit: RishiTools snapshot"
}

# --- 8. Auth + push ---------------------------------------------------------
Write-Host ""
Write-Host "About to push to: $RepoUrl"
Write-Host ""

if ($ghInstalled) {
    $authOk = $false
    try {
        gh auth status 2>&1 | Out-Null
        if ($LASTEXITCODE -eq 0) { $authOk = $true }
    } catch {}
    if (-not $authOk) {
        Write-Host "Running 'gh auth login' - follow the browser prompts."
        gh auth login --web --hostname github.com --git-protocol https
    }
    gh auth setup-git
}

Write-Host "Pushing to origin/main..."
try {
    git push -u origin main
    Write-Host ""
    Write-Host "DONE. Repo pushed to $RepoUrl"
} catch {
    Write-Host ""
    Write-Host "Push failed. Common causes:"
    Write-Host "  1. Auth not configured - install GitHub CLI and rerun, or"
    Write-Host "     create a Personal Access Token at https://github.com/settings/tokens"
    Write-Host "     (scope: 'repo') and use it as the password when prompted."
    Write-Host "  2. Remote already has commits - run:  git pull --rebase origin main"
    Write-Host "     then rerun this script."
    exit 1
}

Write-Host ""
Write-Host "From here on:"
Write-Host "  git status                       - see what's changed"
Write-Host "  git add . ; git commit -m '...'  - snapshot"
Write-Host "  git push                         - send to GitHub"
