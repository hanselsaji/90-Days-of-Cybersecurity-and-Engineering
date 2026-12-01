# SKIP A DAY
# Adds a date to the "Days Off" sheet of the tracker. Every later day, project and the exam date
# move forward by one. Works whether or not the tracker is open in Excel.
param([string]$Date, [string]$Reason, [switch]$Quiet, [string]$TrackerPath)

$tracker = if ($TrackerPath) { $TrackerPath } else { Join-Path $env:OneDrive '90-Day Tracker.xlsx' }
if (-not (Test-Path $tracker)) { Write-Host "Tracker not found at $tracker" -ForegroundColor Red; Read-Host 'Press Enter'; exit 1 }

if (-not $Date) {
    Write-Host ""
    Write-Host "  SKIP A DAY: the plan moves forward, nothing is lost" -ForegroundColor Cyan
    Write-Host "  1  Today    ($((Get-Date).ToString('ddd dd MMM')))"
    Write-Host "  2  Tomorrow ($((Get-Date).AddDays(1).ToString('ddd dd MMM')))"
    Write-Host "  3  Another date"
    $choice = Read-Host "  Choose 1, 2 or 3"
    switch ($choice) {
        '1' { $day = (Get-Date).Date }
        '2' { $day = (Get-Date).Date.AddDays(1) }
        '3' {
            $txt = Read-Host "  Date (e.g. 25-12-2026)"
            $day = $null
            foreach ($fmt in 'dd-MM-yyyy','d-M-yyyy','dd/MM/yyyy','d/M/yyyy','yyyy-MM-dd','dd-MMM-yyyy','d MMM yyyy') {
                try { $day = [datetime]::ParseExact($txt.Trim(), $fmt, [Globalization.CultureInfo]::InvariantCulture); break } catch {}
            }
            if (-not $day) { Write-Host "  Couldn't read that date." -ForegroundColor Red; Read-Host 'Press Enter'; exit 1 }
        }
        default { Write-Host "  Cancelled."; Start-Sleep 1; exit }
    }
    if (-not $Reason) { $Reason = Read-Host "  Reason (optional, Enter to skip)" }
} else { $day = [datetime]::Parse($Date).Date }

# Use the open tracker if Excel has it, otherwise open it in the background
$xl = $null; $wb = $null; $opened = $false
try { $xl = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application') } catch {}
if ($xl) { foreach ($w in $xl.Workbooks) { if ($w.FullName -eq $tracker) { $wb = $w } } }
if (-not $wb) {
    $xl = New-Object -ComObject Excel.Application; $xl.Visible = $false; $xl.DisplayAlerts = $false
    $wb = $xl.Workbooks.Open($tracker); $opened = $true
}
try {
    $d = $wb.Worksheets.Item('Days Off')
    $oa = $day.ToOADate(); $row = $null
    for ($r = 5; $r -le 200; $r++) {
        $v = $d.Cells.Item($r, 1).Value2
        if ($v -eq $oa) { Write-Host "  $($day.ToString('ddd dd MMM yyyy')) is already a day off." -ForegroundColor Yellow; $row = -1; break }
        if ($null -eq $v -and -not $row) { $row = $r }
    }
    if ($row -gt 0) {
        $d.Range("A$row").Value2 = [double]$oa
        if ($Reason) { $d.Range("B$row").Value2 = [string]$Reason }
        $xl.Calculate()
        $finish = $wb.Worksheets.Item('Today').Range('B22').Text
        $wb.Save()
        Write-Host ""
        Write-Host "  Day off added: $($day.ToString('dddd dd MMM yyyy'))" -ForegroundColor Green
        Write-Host "  Your plan moved forward by one day. New finish / exam date: $finish" -ForegroundColor Green
        Write-Host "  (To undo: tracker > Days Off sheet > delete that date.)" -ForegroundColor DarkGray
    }
} finally {
    if ($opened) { $wb.Close($true); $xl.Quit() }
    [Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}
if (-not $Quiet) { Write-Host ""; Read-Host "Press Enter to close" }
