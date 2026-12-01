# SAVE MY WORK
# Commits everything you changed today with a clear message, and pushes to GitHub if connected.

$repo = Split-Path $PSScriptRoot -Parent
Set-Location $repo

$latest = Get-ChildItem (Join-Path $repo 'DAILY-LEARNING') -Filter 'day-*.md' -ErrorAction SilentlyContinue | Sort-Object Name | Select-Object -Last 1
$msg = 'Update learning notes'
if ($latest) {
    $title = (Get-Content $latest.FullName -TotalCount 1 -Encoding UTF8) -replace '^#\s*',''
    $msg = $title.Replace([string][char]0x2013, '-')
}

git add -A
if (-not (git status --porcelain)) {
    Write-Host "Nothing new to save." -ForegroundColor Yellow
} else {
    git commit -m $msg | Out-Null
    Write-Host "Saved: $msg" -ForegroundColor Green
    if (git remote) {
        git push
        if ($LASTEXITCODE -eq 0) { Write-Host "Pushed to GitHub." -ForegroundColor Green }
        else { Write-Host "Push failed. Check your internet and try again." -ForegroundColor Red }
    } else {
        Write-Host "(Not connected to GitHub yet; saved on this laptop only.)" -ForegroundColor DarkGray
    }
}
Write-Host ""
Write-Host "Now mark today Done in the Excel tracker: Status, Hours, Understanding." -ForegroundColor Cyan
Read-Host "Press Enter to close"
