# Study mode helpers: a dedicated "Study" virtual desktop + notifications off while studying.
# Used by Start-Day.ps1 (Enter-StudyMode) and Save-Work.ps1 (Exit-StudyMode).

Add-Type -Namespace Study -Name Keys -MemberDefinition @'
[DllImport("user32.dll")] public static extern void keybd_event(byte vk, byte scan, uint flags, System.UIntPtr extra);
'@

$script:VD = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\VirtualDesktops'

function Send-Combo([byte[]]$mods, [byte]$key, [bool]$extended = $false) {
    $ext = if ($extended) { 1 } else { 0 }
    foreach ($m in $mods) { [Study.Keys]::keybd_event($m, 0, 0, [UIntPtr]::Zero) }
    [Study.Keys]::keybd_event($key, 0, $ext, [UIntPtr]::Zero)
    [Study.Keys]::keybd_event($key, 0, $ext -bor 2, [UIntPtr]::Zero)
    [array]::Reverse($mods); foreach ($m in $mods) { [Study.Keys]::keybd_event($m, 0, 2, [UIntPtr]::Zero) }
    Start-Sleep -Milliseconds 450
}
$WIN = 0x5B; $CTRL = 0x11

function Get-DesktopState {
    $p = Get-ItemProperty $script:VD
    $ids = @(); $raw = $p.VirtualDesktopIDs
    for ($i = 0; $i -lt $raw.Length; $i += 16) { $ids += [guid][byte[]]$raw[$i..($i + 15)] }
    $cur = if ($p.CurrentVirtualDesktop) { [guid][byte[]]$p.CurrentVirtualDesktop } else { $ids[0] }
    [pscustomobject]@{ Ids = $ids; Current = $cur; Index = [array]::IndexOf($ids, $cur) }
}
function Get-DesktopName([guid]$id) {
    $k = Join-Path $script:VD "Desktops\{$($id.ToString().ToUpper())}"
    if (Test-Path $k) { (Get-ItemProperty $k -ErrorAction SilentlyContinue).Name }
}
function Set-DesktopName([guid]$id, [string]$name) {
    $k = Join-Path $script:VD "Desktops\{$($id.ToString().ToUpper())}"
    if (-not (Test-Path $k)) { New-Item $k -Force | Out-Null }
    Set-ItemProperty $k -Name Name -Value $name
}
function Move-ToDesktopIndex([int]$target) {
    # One step at a time, re-checking where we are, so a missed key press can't leave us on the wrong desktop
    for ($try = 0; $try -lt 25; $try++) {
        $s = Get-DesktopState
        if ($s.Index -eq $target) { return }
        $arrow = if ($target -gt $s.Index) { 0x27 } else { 0x25 }
        Send-Combo @($WIN, $CTRL) $arrow $true
        Start-Sleep -Milliseconds 250
    }
}

function Enter-StudyMode {
    $s = Get-DesktopState
    $study = $s.Ids | Where-Object { (Get-DesktopName $_) -eq 'Study' } | Select-Object -First 1
    if ($study) {
        if ($study -ne $s.Current) { Move-ToDesktopIndex ([array]::IndexOf($s.Ids, $study)) }
    } else {
        Send-Combo @($WIN, $CTRL) 0x44          # Win+Ctrl+D: new desktop, switches to it
        Start-Sleep -Milliseconds 600
        Set-DesktopName (Get-DesktopState).Current 'Study'
    }
    # Notifications off while studying (Save My Work turns them back on)
    Set-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\PushNotifications' -Name ToastEnabled -Value 0 -Type DWord
}

function Exit-StudyMode {
    Set-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\PushNotifications' -Name ToastEnabled -Value 1 -Type DWord
    Move-ToDesktopIndex 0                         # back to your main desktop; Study desktop stays for tomorrow
}
