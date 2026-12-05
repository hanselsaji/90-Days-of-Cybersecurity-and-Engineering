# START STUDY DAY
# Creates today's note from the plan (or reopens it), then opens VS Code, the Excel tracker
# and today's Security+ videos. If you miss a day, it simply continues from the next unfinished day.

param([switch]$NoOpen)
$ErrorActionPreference = 'Stop'
$repo    = Split-Path $PSScriptRoot -Parent
$plan    = Import-Csv (Join-Path $PSScriptRoot 'plan.csv')
$tracker = Join-Path $env:OneDrive '90-Day Tracker.xlsx'
$daily   = Join-Path $repo 'DAILY-LEARNING'
$today   = Get-Date

if (-not $NoOpen) {
    # Record that you studied today, then auto-skip any earlier days you missed
    $log = Join-Path $PSScriptRoot 'study-log.txt'
    $stamp = $today.ToString('yyyy-MM-dd')
    if (-not ((Test-Path $log) -and (Select-String -Path $log -SimpleMatch $stamp -Quiet))) { Add-Content $log $stamp }
    & (Join-Path $PSScriptRoot 'Auto-Skip.ps1')
}

function Get-Links([string]$packed) {
    if (-not $packed) { return @() }
    foreach ($item in ($packed -split '\|\|')) { $p = $item -split '\|', 2; [pscustomobject]@{ Title = $p[0]; Url = $p[1] } }
}
function Fill($template, $row) {
    $t = Get-Content (Join-Path $repo "TEMPLATES\$template") -Raw -Encoding UTF8
    $sp = @(Get-Links $row.SecPlusVideos) | ForEach-Object { "- [ ] [$($_.Title)]($($_.Url))" }
    if (-not $sp) { $sp = @("- $($row.SecPlus)") }
    $ln = @(Get-Links $row.Links) | ForEach-Object { "- [$($_.Title)]($($_.Url))" }
    if (-not $ln) { $ln = @('- (use your notes and the official docs)') }
    $map = @{ DAY=$row.Day; TOPIC=$row.Topic; DATE=$today.ToString('dddd, d MMMM yyyy'); WEEK=$row.Week;
              TRACK=$row.Track; SECPLUS=$row.SecPlus; MATERIALS=$row.Materials; PRACTICAL=$row.Practical;
              SECPLUS_LIST=($sp -join "`n"); LINK_LIST=($ln -join "`n") }
    foreach ($k in $map.Keys) { $t = $t.Replace("{{$k}}", [string]$map[$k]) }
    return $t
}
function Save($path, $text) { [IO.File]::WriteAllText($path, $text, (New-Object Text.UTF8Encoding $false)) }

# Which day? Reopen a note started today, otherwise move to the next day number.
$notes = Get-ChildItem $daily -Filter 'day-*.md' -ErrorAction SilentlyContinue | Sort-Object Name
$started = $notes | Where-Object { $_.CreationTime.Date -eq $today.Date } | Select-Object -Last 1
if ($started) {
    $file = $started.FullName
    $dayNum = [int]($started.BaseName -replace 'day-','')
    Write-Host "Reopening Day $dayNum (you already started it today)." -ForegroundColor Yellow
} elseif ($notes -and -not $NoOpen -and (Select-String -Path $notes[-1].FullName -SimpleMatch '- [ ] Mark the day **Done**' -Quiet) -and
          ((Read-Host "Day $([int]($notes[-1].BaseName -replace 'day-','')) isn't ticked as finished. Press Enter to CONTINUE it, or type N to start the next day") -notmatch '^[nN]')) {
    # Last day not finished: carry on with it
    $file = $notes[-1].FullName
    $dayNum = [int]($notes[-1].BaseName -replace 'day-','')
    Write-Host "Continuing Day $dayNum." -ForegroundColor Yellow
} else {
    $dayNum = if ($notes) { [int]($notes[-1].BaseName -replace 'day-','') + 1 } else { 1 }
    if ($dayNum -gt 90) { Write-Host "All 90 days are done. Congratulations!" -ForegroundColor Green; Read-Host 'Press Enter'; exit }
    $row  = $plan | Where-Object { [int]$_.Day -eq $dayNum }
    $file = Join-Path $daily ('day-{0:D3}.md' -f $dayNum)
    Save $file (Fill 'daily-note.md' $row)
    if ($row.Topic -match 'review|Review' -or $dayNum % 7 -eq 0) {
        $wk = Join-Path $repo ('WEEKLY-REVIEWS\week-{0:D2}.md' -f [int]$row.Week)
        if (-not (Test-Path $wk)) { Save $wk (Fill 'weekly-review.md' $row) }
    }
}
$row = $plan | Where-Object { [int]$_.Day -eq $dayNum }

Write-Host ""
Write-Host "  DAY $dayNum of 90  -  $($row.Topic)" -ForegroundColor Cyan
Write-Host "  Track      : $($row.Track)"
Write-Host "  Security+  : $($row.SecPlus)"
Write-Host "  Practical  : $($row.Practical)"
Write-Host ""

if ($NoOpen) { return }

# Study mode: switch to (or create) the "Study" desktop and silence notifications
. (Join-Path $PSScriptRoot 'StudyMode.ps1')
Write-Host "  Switching to your Study desktop..." -ForegroundColor DarkGray
Enter-StudyMode

# Open everything as new windows so they land on the Study desktop
& code -n $repo $file
if (Test-Path $tracker) { Start-Process $tracker }
$chrome = @("$env:ProgramFiles\Google\Chrome\Application\chrome.exe", "${env:ProgramFiles(x86)}\Google\Chrome\Application\chrome.exe") | Where-Object { Test-Path $_ } | Select-Object -First 1
$links = @(@(Get-Links $row.SecPlusVideos) + @(Get-Links $row.Links) | ForEach-Object { $_.Url } | Where-Object { $_ } | Select-Object -First 8)
if (-not $links) { $links = @('https://www.professormesser.com/security-plus/sy0-701/sy0-701-video/sy0-701-comptia-security-plus-course/') }
if ($chrome) { Start-Process $chrome -ArgumentList (@('--new-window') + $links) } else { $links | ForEach-Object { Start-Process $_ } }
Start-Sleep -Seconds 2
