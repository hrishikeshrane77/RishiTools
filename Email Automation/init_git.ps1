# Run once from this folder to initialize the local git repo.
# Usage:  open PowerShell, cd "C:\Hrishi\RishiTools\Email Automation", then:  .\init_git.ps1

# Clean any partial .git left by sandbox attempts
if (Test-Path .git) {
    Write-Host "Removing existing .git ..."
    Remove-Item -Recurse -Force .git
}

git init -b main
git config user.email "hrishikeshr@hotmail.com"
git config user.name  "hrishikeshrane77"

git add .
git commit -m "Initial commit: working state after May 27 truncation repair

- AUTO_MOVE_RULES paths corrected to 0_AVS/0_VIP and 0_AVS/0_Team
- Repaired truncated tails in action_required_tracker.py,
  file_to_archive.py, recommend_folders.py"

Write-Host ""
Write-Host "Done. Useful from here on:"
Write-Host "  git status                     - see what's changed"
Write-Host "  git diff                       - see line-level changes"
Write-Host "  git log --oneline              - history"
Write-Host "  git commit -am 'message'       - snapshot current state"
Write-Host "  git checkout -- file.py        - revert a file to last commit"
