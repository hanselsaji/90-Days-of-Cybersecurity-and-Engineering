# AUTO-SKIP
# Any past study day on which you didn't study is added to the tracker's "Days Off" sheet,
# so the plan moves forward by itself. A day counts as studied if, on that date, you ran
# Start Study Day, edited a daily note, or saved work to Git.
# Each date is checked only once: if you delete an auto-skipped date, it is not added back.
# Runs from Start Study Day, at login, and every night (scheduled task "Study Auto-Skip").
param([switch]$Quiet, [string]$TrackerPath, [string]$AsOf)

$repo    = Split-Path $PSScriptRoot -Parent
$tracker = if ($TrackerPath) { $TrackerPath } else { Join-Path $env:OneDrive '90-Day Tracker.xlsx' }
$log     = Join-Path $PSScriptRoot 'study-log.txt'
$state   = Join-Path $PSScriptRoot 'auto-skip-state.txt'
$today   = if ($AsOf) { [datetime]::ParseExact($AsOf, 'yyyy-MM-dd', $null) } else { (Get-Date).Date }
function Say($msg, $color = 'Gray') { if (-not $Quiet) { Write-Host $msg -ForegroundColor $color } }
if (-not (Test-Path $tracker)) { Say "Tracker not found: $tracker" Red; exit 1 }

# --- Dates you studied ---
$studied = @{}
if (Test-Path $log) { Get-Content $log | Where-Object { $_ -match '^\d{4}-\d{2}-\d{2}$' } | ForEach-Object { $studied[$_] = $true } }
Get-ChildItem (Join-Path $repo 'DAILY-LEARNING') -Filter 'day-*.md' -ErrorAction SilentlyContinue |
    ForEach-Object { $studied[$_.LastWriteTime.ToString('yyyy-MM-dd')] = $true; $studied[$_.CreationTime.ToString('yyyy-MM-dd')] = $true }
git -C $repo log --format=%cd --date=format-local:%Y-%m-%d 2>$null | ForEach-Object { $studied[$_.Trim()] = $true }

$lastChecked = $null
if (Test-Path $state) { try { $lastChecked = [datetime]::ParseExact((Get-Content $state -TotalCount 1).Trim(), 'yyyy-MM-dd', $null) } catch {} }

# --- Open the tracker (use Excel's copy if it's already open) ---
$xl = $null; $wb = $null; $opened = $false
try { $xl = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application') } catch {}
if ($xl) { foreach ($w in $xl.Workbooks) { if ($w.FullName -eq $tracker) { $wb = $w } } }
if (-not $wb) {
    $xl = New-Object -ComObject Excel.Application; $xl.Visible = $false; $xl.DisplayAlerts = $false
    $wb = $xl.Workbooks.Open($tracker); $opened = $true
}
$added = @()
try {
    $t = $wb.Worksheets.Item('Today'); $d = $wb.Worksheets.Item('Days Off')
    $start = [datetime]::FromOADate([double]$t.Range('B4').Value2).Date
    $rest  = [string]$t.Range('B5').Text
    $off = @{}; $firstEmpty = $null
    for ($r = 5; $r -le 200; $r++) {
        $v = $d.Range("A$r").Value2
        if ($null -eq $v -or "$v" -eq '') { if (-not $firstEmpty) { $firstEmpty = $r } }
        else { try { $off[[datetime]::FromOADate([double]$v).ToString('yyyy-MM-dd')] = $true } catch {} }
    }
    $from = $start
    if ($lastChecked -and $lastChecked.AddDays(1) -gt $from) { $from = $lastChecked.AddDays(1) }
    $row = $firstEmpty
    for ($day = $from; $day -lt $today; $day = $day.AddDays(1)) {
        $key = $day.ToString('yyyy-MM-dd')
        if ($rest -and $rest -ne 'None' -and $day.DayOfWeek.ToString() -eq $rest) { continue }
        if ($off[$key] -or $studied[$key]) { continue }
        if (-not $row -or $row -gt 200) { break }
        $d.Range("A$row").Value2 = [double]$day.ToOADate()
        $d.Range("B$row").Value2 = 'Auto-skipped (no study that day)'
        $added += $day; $row++
    }
    if ($added.Count) { $xl.Calculate(); $wb.Save() }
    $finish = $t.Range('B22').Text
} finally {
    if ($opened) { $wb.Close($true); $xl.Quit() }
    [Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}
if ($today.AddDays(-1) -ge $start) { Set-Content $state $today.AddDays(-1).ToString('yyyy-MM-dd') }

if ($added.Count) {
    Say ("Auto-skipped {0} missed day(s): {1}" -f $added.Count, (($added | ForEach-Object { $_.ToString('ddd dd MMM') }) -join ', ')) Yellow
    Say "Your plan moved forward. New finish / exam date: $finish" Yellow
    Say "(Did study on one of those days? Delete it from the Days Off sheet.)" DarkGray
} else { Say "No missed days." DarkGray }
