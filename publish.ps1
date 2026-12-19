# Scrapes fresh prices and publishes them to GitHub Pages.
# Scheduled with Windows Task Scheduler (weekdays 08:00, 12:00, 16:00, 20:00).

Set-Location $PSScriptRoot
$log = Join-Path $PSScriptRoot "logs\publish.log"
New-Item -ItemType Directory -Force (Split-Path $log) | Out-Null

function Write-Log($message) {
    "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')  $message" | Out-File -Append -Encoding utf8 $log
}

Write-Log "=== Run started ==="

git pull --rebase --quiet 2>&1 | Out-File -Append -Encoding utf8 $log

.\.venv\Scripts\python.exe scraper.py 2>&1 | Out-File -Append -Encoding utf8 $log
if ($LASTEXITCODE -ne 0) {
    Write-Log "Scraper failed (exit code $LASTEXITCODE)"
    exit 1
}

git add data docs
git diff --staged --quiet
if ($LASTEXITCODE -eq 0) {
    Write-Log "No changes to publish"
    exit 0
}

$stamp = (Get-Date).ToUniversalTime().ToString("yyyy-MM-dd HH:mm")
git commit --quiet -m "Update prices $stamp UTC" 2>&1 | Out-File -Append -Encoding utf8 $log
git push --quiet 2>&1 | Out-File -Append -Encoding utf8 $log
Write-Log "Published"
