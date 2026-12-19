<# :
@echo off
title Laptop Check Pro
set "SELF=%~f0"
net session >nul 2>&1 || (
  echo Requesting Administrator rights - please click YES...
  powershell -NoProfile -Command "Start-Process -FilePath $env:SELF -Verb RunAs" && exit /b
)
powershell -NoProfile -ExecutionPolicy Bypass -Command "iex ([IO.File]::ReadAllText($env:SELF))"
echo.
pause
exit /b
#>

# =====================================================================
#  LAPTOP CHECK PRO  -  used-laptop inspection tool (Windows 10/11)
#  Runs automatic checks + guided manual tests, then opens a report.
# =====================================================================
# ---- Optional Telegram (leave empty to disable) ----
if (-not $TelegramBotToken) { $TelegramBotToken = '' }
if (-not $TelegramChatId)   { $TelegramChatId   = '' }
# -----------------------------------------------------
$ErrorActionPreference = 'SilentlyContinue'
$ProgressPreference    = 'SilentlyContinue'

$stamp = Get-Date -Format 'yyyy-MM-dd_HHmm'
$out   = Join-Path ([Environment]::GetFolderPath('Desktop')) "Laptop_Check_$stamp"
New-Item -ItemType Directory -Path $out -Force | Out-Null

$R = New-Object System.Collections.ArrayList
$K = @{}
function Add-R($cat, $item, $val, $st = 'INFO', $note = '') {
    [void]$R.Add([pscustomobject]@{ Cat = $cat; Item = $item; Value = "$val"; St = $st; Note = $note })
}
function GB($b) { [math]::Round([double]$b / 1GB, 1) }
function Step($t) { Write-Host ""; Write-Host ">> $t" -ForegroundColor Cyan }
$global:LcStop = $false
function Test-Stop {
    try {
        while ([Console]::KeyAvailable) {
            $kk = [Console]::ReadKey($true).KeyChar
            if ($kk -eq '0' -and -not $global:LcStop) {
                $global:LcStop = $true
                Write-Host ""; Write-Host ">> [0] pressed: stopping tests - making report and sending..." -ForegroundColor Magenta
            }
        }
    } catch {}
    return $global:LcStop
}
function Wait-BgJob($job, $timeoutSec) {
    $swb = [Diagnostics.Stopwatch]::StartNew(); $nextMsg = 15
    while ($job.State -in 'Running', 'NotStarted') {
        if (Test-Stop) { Stop-Job $job; return 'stopped' }
        if ($swb.Elapsed.TotalSeconds -gt $timeoutSec) { Stop-Job $job; return 'timeout' }
        if ($swb.Elapsed.TotalSeconds -ge $nextMsg) { Write-Host ("   ...{0:N0} s  (press 0 to stop)" -f $swb.Elapsed.TotalSeconds); $nextMsg += 15 }
        Start-Sleep -Milliseconds 500
    }
    if ($job.State -eq 'Failed') { return 'failed' }
    return 'done'
}
function Go($flag) { if (Test-Stop) { return $false }; return [bool]$flag }
function Ask($cat, $item, $question, $failNote) {
    $a = Read-Host "   $question  (Y = yes / N = no / Enter = skip)"
    if ($a -match '^[Yy]') { Add-R $cat $item 'Tested OK' 'PASS' }
    elseif ($a -match '^[Nn]') { Add-R $cat $item 'Problem found' 'FAIL' $failNote }
    else { Add-R $cat $item 'Not tested' 'SKIP' 'មិនទាន់តេស្ត' }
}

$SendTG = {
# Telegram: send summary + full report (automatic when a token is given)
if ($TelegramBotToken) {
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    $api = "https://api.telegram.org/bot$TelegramBotToken"
    $tgLog = Join-Path $out 'telegram_log.txt'
    if (-not $TelegramChatId) {
        try { $u = Invoke-RestMethod "$api/getUpdates" -ErrorAction Stop } catch { $u = $null; Add-Content $tgLog "getUpdates error: $($_.Exception.Message)" }
        $chats = @()
        foreach ($x in @($u.result)) {
            if ($x.message)        { $chats += $x.message.chat }
            if ($x.my_chat_member) { $chats += $x.my_chat_member.chat }
            if ($x.channel_post)   { $chats += $x.channel_post.chat }
        }
        $grp  = @($chats | Where-Object { $_.type -in 'group', 'supergroup', 'channel' }) | Select-Object -Last 1
        $pick = if ($grp) { $grp } else { @($chats) | Select-Object -Last 1 }
        if ($pick) {
            $TelegramChatId = "$($pick.id)"
            $tgName = if ($pick.title) { $pick.title } else { $pick.first_name }
            Write-Host "   Telegram chat found: $tgName  (chat id: $TelegramChatId)" -ForegroundColor Green
            Write-Host "   IMPORTANT: add this line to your Gist so it always works:  `$TelegramChatId = '$TelegramChatId'" -ForegroundColor Yellow
        }
    }
    if (-not $TelegramChatId) {
        Write-Host "Telegram NOT sent: no chat id. Telegram keeps bot messages only 24 hours." -ForegroundColor Red
        Write-Host "  Fix: in your group send /start@Checks_Laptop_bot, run again, then put the chat id in your Gist." -ForegroundColor Red
    } else {
        Write-Host "Sending report to Telegram..." -ForegroundColor Yellow
        function Send-TG([string[]]$fargs) {
            $tr = (& curl.exe -s -S @fargs 2>&1) -join ' '
            Add-Content $tgLog $tr
            return $tr
        }
        $hasCurl = [bool](Get-Command curl.exe -ErrorAction SilentlyContinue)
        $sumFile = Join-Path $out 'SUMMARY_tg.txt'
        $sumTxt = if ($summary.Length -gt 3900) { $summary.Substring(0, 3900) + "`r`n..." } else { $summary }
        [IO.File]::WriteAllText($sumFile, $sumTxt, (New-Object System.Text.UTF8Encoding($false)))
        $tgFile = Join-Path $out ("Report_{0}_{1}.html" -f ($K.Serial -replace '[^\w-]', ''), $stamp)
        Copy-Item "$out\REPORT.html" $tgFile -Force
        $cap = "{0} | S/N {1} | PASS {2} WARN {3} FAIL {4}" -f $K.Model, $K.Serial, $pass, $warns.Count, $fails.Count
        if ($hasCurl) {
            $tr = Send-TG @('-X', 'POST', "$api/sendMessage", '-d', "chat_id=$TelegramChatId", '--data-urlencode', "text@$sumFile")
            if ($tr -match '"migrate_to_chat_id":(-?\d+)') {
                $TelegramChatId = $matches[1]
                Write-Host "   Group was upgraded - new chat id: $TelegramChatId (put this in your Gist)" -ForegroundColor Yellow
                $tr = Send-TG @('-X', 'POST', "$api/sendMessage", '-d', "chat_id=$TelegramChatId", '--data-urlencode', "text@$sumFile")
            }
            $r2 = Send-TG @('-X', 'POST', "$api/sendDocument", '-F', "chat_id=$TelegramChatId", '-F', "caption=$cap", '-F', "document=@$tgFile")
            if (Test-Path "$out\battery-report.html") { [void](Send-TG @('-X', 'POST', "$api/sendDocument", '-F', "chat_id=$TelegramChatId", '-F', "document=@$out\battery-report.html")) }
        } else {
            $body = [Text.Encoding]::UTF8.GetBytes((@{ chat_id = $TelegramChatId; text = $sumTxt } | ConvertTo-Json))
            try { $rr = Invoke-RestMethod "$api/sendMessage" -Method Post -ContentType 'application/json; charset=utf-8' -Body $body -ErrorAction Stop; $tr = '"ok":true' } catch { $tr = "error: $($_.Exception.Message)" }
            $r2 = 'curl.exe not found - files not sent (Windows too old)'
            Add-Content $tgLog $tr; Add-Content $tgLog $r2
        }
        if ($tr -match '"ok":true') { Write-Host "Telegram: summary sent." -ForegroundColor Green }
        else {
            Write-Host "Telegram ERROR: $tr" -ForegroundColor Red
            if ($tr -match 'chat not found')   { Write-Host "  -> Wrong chat id, or the bot is not in the group. Add the bot to the group again." -ForegroundColor Red }
            if ($tr -match 'Unauthorized')     { Write-Host "  -> Wrong bot token. Check the token in your Gist." -ForegroundColor Red }
            if ($tr -match 'not enough rights|kicked|blocked') { Write-Host "  -> The bot was removed/blocked, or cannot post in the group." -ForegroundColor Red }
            if ($tr -match 'Could not resolve|timed out|SSL|schannel') { Write-Host "  -> Internet/firewall problem on this laptop." -ForegroundColor Red }
        }
        if ($r2 -match '"ok":true') { Write-Host "Telegram: full report sent." -ForegroundColor Green } else { Write-Host "Telegram file error: $r2" -ForegroundColor Red }
        Write-Host "Telegram log: $tgLog" -ForegroundColor DarkGray
    }
}

}

Clear-Host
Write-Host "==============================================" -ForegroundColor Green
Write-Host "            LAPTOP CHECK PRO" -ForegroundColor Green
Write-Host "==============================================" -ForegroundColor Green
Write-Host "Report folder: $out"
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $isAdmin) { Write-Host "WARNING: not Administrator - SSD/BIOS/speed checks may be limited." -ForegroundColor Yellow }

Write-Host ""
if ($Tests -and -not $Mode) { $Mode = '6' }
if (-not $Mode) {
    Write-Host "Choose test mode (AUTO - no questions during the test):" -ForegroundColor Cyan
    Write-Host "  [1] Buy check - automatic hardware inspection"
    Write-Host "  [2] PRO - buy check + Excel + Big Data (1,100,000 x 16,000) + design/video/gaming profile"
    Write-Host "  [3] Excel + Big Data only"
    Write-Host "  [4] Design / Video / Game / IT profile only"
    Write-Host "  [5] Send the LAST report to Telegram again (no test)"
    Write-Host "  [6] CHOOSE tests (battery life 1 min, battery, SSD, CPU... pick any)"
    Write-Host "  Tip: skip parts with  $Skip='stress,excel,big,perf'  before the command" -ForegroundColor DarkGray
    Write-Host "  Starting [2] PRO automatically in 10 seconds - press 1-6 to choose..." -ForegroundColor Yellow
    $Mode = '2'
    $endT = (Get-Date).AddSeconds(10)
    try {
        while ((Get-Date) -lt $endT) {
            if ([Console]::KeyAvailable) { $kc = [string][Console]::ReadKey($true).KeyChar; if ('123456'.Contains($kc) -and $kc) { $Mode = $kc; break } }
            Start-Sleep -Milliseconds 100
        }
    } catch {}
}
$Mode = "$Mode"
Write-Host "Mode: $Mode" -ForegroundColor Green
Write-Host "TIP: press 0 at any time to STOP the tests and send the report of tests already done." -ForegroundColor Magenta
$doBuy   = $Mode -notin '3', '4'
$doExcel = $Mode -in '2', '3'
$doBig   = $Mode -in '2', '3'
$doPerf  = $Mode -in '2', '4'
$sk = "$Skip".ToLower()
$doStress = $sk -notmatch 'stress'
$doBat = $doBuy; $doSSD = $doBuy; $doDev = $doBuy; $doWin = $doBuy; $doBios = $doBuy; $doBatLife = $false
if ($Mode -eq '6') {
    if (-not $Tests) {
        Write-Host ""
        Write-Host "Choose tests (type numbers, e.g. 1,2,6):" -ForegroundColor Cyan
        Write-Host "  1  Battery health + charger        (5 s)"
        Write-Host "  2  Battery LIFE test - unplug      (1 min)"
        Write-Host "  3  SSD health                      (5 s)"
        Write-Host "  4  Screen, Wi-Fi, keyboard, camera (10 s)"
        Write-Host "  5  Windows, Excel, BIOS            (20 s)"
        Write-Host "  6  CPU stress + heat               (1 min)"
        Write-Host "  7  Excel big-data test             (2-10 min)"
        Write-Host "  8  Big Data 1.1M x 16,000          (up to 2 min)"
        Write-Host "  9  Design / Video / Game profile   (1 min)"
        $Tests = Read-Host "Tests"
    }
    $sel = @("$Tests" -split '[,\s]+' | Where-Object { $_ })
    $doBat = $sel -contains '1'; $doBatLife = $sel -contains '2'; $doSSD = $sel -contains '3'; $doDev = $sel -contains '4'
    $doWin = $sel -contains '5'; $doBios = $sel -contains '5'; $doStress = $sel -contains '6'
    $doExcel = $sel -contains '7'; $doBig = $sel -contains '8'; $doPerf = $sel -contains '9'
    $doBuy = $doBat -or $doSSD -or $doDev -or $doWin -or $doStress
    Write-Host ("Selected tests: " + ($sel -join ', ')) -ForegroundColor Green
}
if ($sk -match 'excel') { $doExcel = $false }
if ($sk -match 'big')   { $doBig = $false }
if ($sk -match 'perf')  { $doPerf = $false }
if ($sk) { Write-Host "Skipping: $sk" -ForegroundColor Yellow }

# ---- Mode 5: re-send the last report, no testing ----
if ($Mode -eq '5') {
    if (-not (Get-ChildItem $out -Force)) { Remove-Item $out -Force }
    $desk = [Environment]::GetFolderPath('Desktop')
    $last = Get-ChildItem $desk -Directory -Filter 'Laptop_Check_*' | Where-Object { Test-Path (Join-Path $_.FullName 'SUMMARY.txt') } | Sort-Object LastWriteTime -Descending | Select-Object -First 1
    if (-not $last) { Write-Host "No earlier report found on the Desktop (Laptop_Check_... with SUMMARY.txt)." -ForegroundColor Red; return }
    $out = $last.FullName
    Write-Host "Re-sending report from: $out" -ForegroundColor Green
    $summary = [IO.File]::ReadAllText((Join-Path $out 'SUMMARY.txt'), [Text.Encoding]::UTF8)
    if ($summary -match 'S/N:\s*(\S+)') { $K.Serial = $matches[1] }
    if ($summary -match '🖥\s*(.+?)\s*\|') { $K.Model = $matches[1] }
    $pass = 0; $nw = 0; $nf = 0
    if ($summary -match 'PASS (\d+) · WARN (\d+) · FAIL (\d+)') { $pass = [int]$matches[1]; $nw = [int]$matches[2]; $nf = [int]$matches[3] }
    $warns = @(1..$nw | Where-Object { $nw -gt 0 }); $fails = @(1..$nf | Where-Object { $nf -gt 0 })
    $stamp = $last.Name -replace '^Laptop_Check_', ''
    if (-not $TelegramBotToken) { Write-Host "No Telegram token - use the tinyurl command." -ForegroundColor Red; return }
    & $SendTG
    return
}

# ---------------------------------------------------------------------
Step "[1/7] Spec check: model, CPU, RAM"
$cs   = Get-CimInstance Win32_ComputerSystem
$csp  = Get-CimInstance Win32_ComputerSystemProduct
$bios = Get-CimInstance Win32_BIOS
$serial = "$($bios.SerialNumber)".Trim()
$K.Model = "$($csp.Version)"; $K.Serial = $serial
Add-R 'System' 'Brand' $cs.Manufacturer
Add-R 'System' 'Model' ("{0}  ({1})" -f $csp.Version, $csp.Name) 'INFO' 'ត្រូវដូចក្នុង Quote'
Add-R 'System' 'Serial Number' $serial 'INFO' 'ដាក់ Serial ក្នុង pcsupport.lenovo.com/warrantylookup ដើម្បីមើល spec ដើម និងការធានា'
Add-R 'System' 'BIOS version' ("{0}  ({1})" -f $bios.SMBIOSBIOSVersion, $bios.ReleaseDate)

$cpu = Get-CimInstance Win32_Processor | Select-Object -First 1
$cpuName = ($cpu.Name -replace '\s+', ' ').Trim()
$K.CPU = ($cpuName -replace '\(R\)|\(TM\)|CPU|@.*|\d+th Gen ','' -replace '\s+',' ').Trim(); $K.Cores = $cpu.NumberOfCores; $K.Threads = $cpu.NumberOfLogicalProcessors
if ($cpu.NumberOfCores -ge 4) { Add-R 'CPU' 'Processor' $cpuName 'PASS' 'គ្រប់គ្រាន់សម្រាប់ Excel' }
else { Add-R 'CPU' 'Processor' $cpuName 'WARN' 'តិចជាង 4 core - យឺតសម្រាប់ Excel ធំ' }
Add-R 'CPU' 'Cores / Threads' ("{0} / {1}" -f $cpu.NumberOfCores, $cpu.NumberOfLogicalProcessors)

$mods  = @(Get-CimInstance Win32_PhysicalMemory)
$ramGB = GB (($mods | Measure-Object Capacity -Sum).Sum); $K.RAM = $ramGB
if ($ramGB -ge 15)    { Add-R 'RAM' 'Total RAM' "$ramGB GB" 'PASS' 'ល្អសម្រាប់ Excel ធំ' }
elseif ($ramGB -ge 8) { Add-R 'RAM' 'Total RAM' "$ramGB GB" 'WARN' '8GB តិចសម្រាប់ Excel ធំ - ត្រូវការ 16GB' }
else                  { Add-R 'RAM' 'Total RAM' "$ramGB GB" 'FAIL' 'RAM តិចពេក' }
$i = 0
foreach ($m in $mods) {
    $i++
    Add-R 'RAM' "Module $i ($($m.DeviceLocator))" ("{0} GB, {1} MHz, {2}" -f (GB $m.Capacity), $m.ConfiguredClockSpeed, "$($m.Manufacturer)".Trim())
}

if ($doBuy) {
# ---------------------------------------------------------------------
if (Go $doBat) {
Step "[2/7] Battery report"
$xmlPath = Join-Path $out 'battery.xml'
powercfg /batteryreport /output "$out\battery-report.html" | Out-Null
powercfg /batteryreport /output "$xmlPath" /xml | Out-Null
$foundBat = $false
if (Test-Path $xmlPath) {
    [xml]$bx = Get-Content $xmlPath -Raw
    foreach ($b in @($bx.BatteryReport.Batteries.Battery)) {
        if (-not $b) { continue }
        $foundBat = $true
        $dc = [double]$b.DesignCapacity; $fc = [double]$b.FullChargeCapacity
        if ($dc -gt 0) {
            $h = [math]::Round($fc / $dc * 100, 1); $K.Bat = $h
            $txt = "$h %  (Full $fc / Design $dc mWh)"
            if ($h -ge 80)     { Add-R 'Battery' 'Battery health' $txt 'PASS' 'ថ្មល្អ' }
            elseif ($h -ge 60) { Add-R 'Battery' 'Battery health' $txt 'WARN' 'ថ្មចាស់បន្តិច - តថ្លៃ' }
            else               { Add-R 'Battery' 'Battery health' $txt 'FAIL' 'ថ្មខ្សោយ - ស្នើប្តូរថ្មថ្មី' }
        }
        $cc = "$($b.CycleCount)"
        if ($cc -match '^\d+$') {
            $ccn = [int]$cc; $K.Cyc = $ccn
            if ($ccn -lt 300)     { Add-R 'Battery' 'Cycle count' $ccn 'PASS' 'តិច = ល្អ' }
            elseif ($ccn -lt 600) { Add-R 'Battery' 'Cycle count' $ccn 'WARN' 'ប្រើច្រើនហើយ' }
            else                  { Add-R 'Battery' 'Cycle count' $ccn 'FAIL' 'ប្រើច្រើនណាស់' }
        }
        Add-R 'Battery' 'Battery maker' ("{0} {1}" -f $b.Manufacturer, $b.Id)
    }
}
if (-not $foundBat) { Add-R 'Battery' 'Battery' 'Not detected' 'FAIL' 'រកមិនឃើញថ្ម' }
$wb = Get-CimInstance Win32_Battery | Select-Object -First 1
if ($wb) {
    $chg = if ($wb.BatteryStatus -eq 2) { 'Charger connected' } else { 'On battery' }
    Add-R 'Battery' 'Charge now' ("{0} %  - {1}" -f $wb.EstimatedChargeRemaining, $chg)
}
$bs = Get-CimInstance -Namespace root\wmi -ClassName BatteryStatus | Select-Object -First 1
if ($bs) {
    if ($bs.PowerOnline -and $bs.Charging) { Add-R 'Battery' 'Charger test' ("Charging at {0:N1} W" -f ($bs.ChargeRate / 1000)) 'PASS' 'Charger និងរន្ធសាកដំណើរការ' }
    elseif ($bs.PowerOnline -and $wb.EstimatedChargeRemaining -ge 95) { Add-R 'Battery' 'Charger test' 'Plugged in, battery full' 'PASS' 'Charger ដំណើរការ' }
    elseif ($bs.PowerOnline) { Add-R 'Battery' 'Charger test' 'Plugged in but NOT charging' 'WARN' 'ដោត charger ហើយតែមិនសាក - ពិនិត្យ charger/ថ្ម' }
    else { Add-R 'Battery' 'Charger test' ("On battery, using {0:N1} W" -f ($bs.DischargeRate / 1000)) 'SKIP' 'ដោត charger ដើម្បីតេស្តការសាក' }
}

}
# ---------------------------------------------------------------------
if (Go $doSSD) {
Step "[3/7] SSD / storage health"
foreach ($d in @(Get-PhysicalDisk)) {
    $rc = $d | Get-StorageReliabilityCounter
    if (-not $K.SSD) { $K.SSD = '{0}GB' -f [math]::Round($d.Size / 1GB) }
    if ($d.HealthStatus -eq 'Healthy') { $st = 'PASS'; $n = 'SSD ល្អ' } else { $st = 'FAIL'; $n = 'SSD មានបញ្ហា - កុំទិញ' }
    Add-R 'Storage' $d.FriendlyName ("{0} GB, {1}, {2}" -f (GB $d.Size), $d.MediaType, $d.HealthStatus) $st $n
    if ($rc) {
        if ($rc.Wear -ne $null) {
            $w = [int]$rc.Wear
            if ($w -lt 20)     { Add-R 'Storage' 'SSD wear (used)' "$w %" 'PASS' 'ប្រើតិច' }
            elseif ($w -lt 50) { Add-R 'Storage' 'SSD wear (used)' "$w %" 'WARN' 'ប្រើច្រើនបន្តិច' }
            else               { Add-R 'Storage' 'SSD wear (used)' "$w %" 'FAIL' 'SSD ជិតអស់អាយុ' }
        }
        if ($rc.PowerOnHours) { Add-R 'Storage' 'Power-on hours' $rc.PowerOnHours }
        if ($rc.Temperature)  { Add-R 'Storage' 'SSD temperature' "$($rc.Temperature) C" }
        if ($rc.ReadErrorsUncorrected -gt 0) { Add-R 'Storage' 'Read errors' $rc.ReadErrorsUncorrected 'FAIL' 'SSD មាន error' }
    }
}
$c = Get-CimInstance Win32_LogicalDisk -Filter "DeviceID='C:'"
$K.CFree = GB $c.FreeSpace
Add-R 'Storage' 'Drive C:' ("{0} GB free of {1} GB" -f (GB $c.FreeSpace), (GB $c.Size))

}
# ---------------------------------------------------------------------
if (Go $doDev) {
Step "[4/7] Screen, Wi-Fi, Bluetooth, camera, audio, drivers"
foreach ($v in @(Get-CimInstance Win32_VideoController)) {
    $res = "{0} x {1}" -f $v.CurrentHorizontalResolution, $v.CurrentVerticalResolution
    if ($v.CurrentHorizontalResolution -ge 1920) { Add-R 'Display' $v.Name $res 'PASS' 'Full HD' }
    elseif ($v.CurrentHorizontalResolution) { Add-R 'Display' $v.Name $res 'WARN' 'មិនមែន Full HD' }
}
foreach ($mon in @(Get-CimInstance -Namespace root\wmi -ClassName WmiMonitorBasicDisplayParams)) {
    if ($mon.MaxHorizontalImageSize -gt 0) {
        $inch = [math]::Round([math]::Sqrt([math]::Pow($mon.MaxHorizontalImageSize, 2) + [math]::Pow($mon.MaxVerticalImageSize, 2)) / 2.54, 1)
        Add-R 'Display' 'Screen size (approx.)' "$inch inch"
    }
}
$nets = @(Get-NetAdapter -Physical)
$wifi = $nets | Where-Object { $_.InterfaceDescription -match 'Wi-?Fi|Wireless|802\.11|WLAN' }
if ($wifi) { Add-R 'Network' 'Wi-Fi' (($wifi | ForEach-Object { "$($_.InterfaceDescription) [$($_.Status)]" }) -join '; ') 'PASS' }
else       { Add-R 'Network' 'Wi-Fi' 'Not found' 'FAIL' 'រកមិនឃើញ Wi-Fi' }
$bt = @(Get-PnpDevice -Class Bluetooth -PresentOnly)
if ($bt.Count -gt 0) { Add-R 'Network' 'Bluetooth' 'Detected' 'PASS' } else { Add-R 'Network' 'Bluetooth' 'Not found' 'WARN' }
$cam = @(Get-PnpDevice -Class Camera, Image -PresentOnly | Where-Object { $_.Class -eq 'Camera' -or $_.FriendlyName -match 'Camera|Webcam' })
if ($cam.Count -gt 0) { Add-R 'Devices' 'Webcam' (($cam | ForEach-Object FriendlyName) -join '; ') 'PASS' }
else { Add-R 'Devices' 'Webcam' 'Not found' 'WARN' 'រកមិនឃើញកាមេរ៉ា' }
$snd = @(Get-CimInstance Win32_SoundDevice)
if ($snd.Count -gt 0) { Add-R 'Devices' 'Audio' (($snd | ForEach-Object Name) -join '; ') 'PASS' }
$fp = @(Get-PnpDevice -Class Biometric -PresentOnly)
if ($fp.Count -gt 0) { Add-R 'Devices' 'Fingerprint' 'Detected' 'INFO' }
foreach ($id in @(Get-CimInstance -Namespace root\wmi -ClassName WmiMonitorID)) {
    $mf = -join ($id.ManufacturerName | Where-Object { $_ } | ForEach-Object { [char]$_ })
    $pn = -join ($id.UserFriendlyName | Where-Object { $_ } | ForEach-Object { [char]$_ })
    $pc = -join ($id.ProductCodeID | Where-Object { $_ } | ForEach-Object { [char]$_ })
    Add-R 'Display' 'Panel' ("{0} {1} {2}" -f $mf, $pn, $pc).Trim() 'INFO' 'ប្រភេទអេក្រង់ (ពិនិត្យចំណុចខូចដោយភ្នែក)'
}
$kbd = @(Get-PnpDevice -Class Keyboard -PresentOnly | Where-Object Status -eq 'OK')
if ($kbd.Count) { Add-R 'Input' 'Keyboard' 'Detected, driver OK' 'PASS' } else { Add-R 'Input' 'Keyboard' 'Not detected' 'FAIL' 'Keyboard មិនដំណើរការ' }
$tp = @(Get-PnpDevice -Class Mouse -PresentOnly | Where-Object Status -eq 'OK')
if ($tp.Count) { Add-R 'Input' 'Touchpad / pointing' (($tp | ForEach-Object FriendlyName) -join '; ') 'PASS' } else { Add-R 'Input' 'Touchpad' 'Not detected' 'FAIL' 'Touchpad មិនដំណើរការ' }
$spk = @(Get-PnpDevice -Class AudioEndpoint -PresentOnly | Where-Object { $_.FriendlyName -match 'Speaker' -and $_.Status -eq 'OK' })
if ($spk.Count) { Add-R 'Devices' 'Speakers' 'Detected, OK' 'PASS' } else { Add-R 'Devices' 'Speakers' 'Not found' 'WARN' 'រកមិនឃើញឧបករណ៍បំពងសំឡេង' }
$mic = @(Get-PnpDevice -Class AudioEndpoint -PresentOnly | Where-Object { $_.FriendlyName -match 'Microphone' -and $_.Status -eq 'OK' })
if ($mic.Count) { Add-R 'Devices' 'Microphone' 'Detected, OK' 'PASS' }
$usb = @(Get-PnpDevice -Class USB -PresentOnly)
$usbBad = @($usb | Where-Object { $_.Status -ne 'OK' })
if ($usbBad.Count -eq 0) { Add-R 'Ports' 'USB controllers' ("{0} devices OK" -f $usb.Count) 'PASS' } else { Add-R 'Ports' 'USB' (($usbBad | ForEach-Object FriendlyName) -join '; ') 'WARN' 'មានរន្ធ/ឧបករណ៍ USB error' }
$bad = @(Get-PnpDevice -PresentOnly | Where-Object { $_.Status -ne 'OK' -and $_.Status -ne 'Unknown' })
if ($bad.Count -eq 0) { Add-R 'Devices' 'Driver errors' 'None' 'PASS' 'Driver គ្រប់គ្រាន់' }
else { Add-R 'Devices' 'Driver errors' (($bad | ForEach-Object FriendlyName) -join '; ') 'WARN' 'មានឧបករណ៍ខ្វះ driver ឬខូច' }

}
# ---------------------------------------------------------------------
if (Go $doWin) {
Step "[5/7] Windows, activation, Excel (please wait ~20 sec)"
$os = Get-CimInstance Win32_OperatingSystem
$K.Win = $os.Caption -replace 'Microsoft ', ''
if ($os.Caption -match 'Windows 11') { Add-R 'Windows' 'Version' ("{0} (build {1})" -f $os.Caption, $os.BuildNumber) 'PASS' }
else { Add-R 'Windows' 'Version' ("{0} (build {1})" -f $os.Caption, $os.BuildNumber) 'WARN' 'Windows 10 ឈប់ support ហើយ - ស្នើដំឡើង Windows 11' }
$ljob = Start-Job { @(Get-CimInstance SoftwareLicensingProduct -Filter "ApplicationID='55c92734-d682-4d71-983e-d6ec3f16059f' AND PartialProductKey IS NOT NULL") | ForEach-Object { [int]$_.LicenseStatus } }
$ls0 = Wait-BgJob $ljob 90
$lic = @(Receive-Job $ljob -ErrorAction SilentlyContinue | ForEach-Object { [pscustomobject]@{ LicenseStatus = $_ } })
Remove-Job $ljob -Force
if ($ls0 -ne 'done') { Add-R 'Windows' 'Activation' "Not checked ($ls0)" 'SKIP' }
elseif ($lic | Where-Object { $_.LicenseStatus -eq 1 }) { Add-R 'Windows' 'Activation' 'Activated' 'PASS' 'Windows មាន license' }
else { Add-R 'Windows' 'Activation' 'NOT activated' 'FAIL' 'Windows មិនទាន់ Activate - ស្នើអ្នកលក់' }

$dsr = (dsregcmd /status) -join "`n"
$joined = @()
if ($cs.PartOfDomain) { $joined += "Domain: $($cs.Domain)" }
if ($dsr -match 'AzureAdJoined\s*:\s*YES') { $joined += 'Azure AD / company account' }
if ($joined.Count -gt 0) { Add-R 'Windows' 'Company lock' ($joined -join '; ') 'WARN' 'ម៉ាស៊ីននៅជាប់ក្រុមហ៊ុនចាស់ - ស្នើឱ្យដោះ' }
else { Add-R 'Windows' 'Company lock' 'Not joined' 'PASS' }

$xl = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe').'(default)'
if ($xl) {
    $ver = (Get-Item $xl).VersionInfo.ProductVersion
    $K.Excel = if ($xl -match 'x86') { '32' } else { '64' }
    if ($xl -match 'x86') { Add-R 'Excel' 'Excel' "32-bit, v$ver" 'WARN' 'ត្រូវការ Office 64-bit សម្រាប់ data ធំ' }
    else { Add-R 'Excel' 'Excel' "64-bit, v$ver" 'PASS' 'ល្អសម្រាប់ data ធំ' }
} else { $K.Excel = 'none'; Add-R 'Excel' 'Excel' 'Not installed' 'WARN' 'មិនទាន់មាន Excel - ស្នើអ្នកលក់ដំឡើង' }

}
# ---------------------------------------------------------------------
if (Go $doBios) {
Step "[6/7] BIOS security (Lenovo)"
$pw = Get-CimInstance -Namespace root\wmi -ClassName Lenovo_BiosPasswordSettings
if ($pw) {
    if ($pw.PasswordState -eq 0) { Add-R 'BIOS' 'BIOS password' 'None' 'PASS' 'គ្មាន password' }
    else { Add-R 'BIOS' 'BIOS password' "Set (state $($pw.PasswordState))" 'FAIL' 'មាន BIOS password - ត្រូវឱ្យអ្នកលក់ដោះមុនទិញ' }
} else { Add-R 'BIOS' 'BIOS password' 'Cannot read' 'SKIP' 'ចុច F1 ពេលបើកម៉ាស៊ីនដើម្បីពិនិត្យ' }
$ct = Get-CimInstance -Namespace root\wmi -ClassName Lenovo_BiosSetting | Where-Object { $_.CurrentSetting -match 'Computrace|Absolute' }
if ($ct) { Add-R 'BIOS' 'Anti-theft module' (($ct | ForEach-Object CurrentSetting) -join '; ') 'INFO' }

}
# ---------------------------------------------------------------------
Step "[7/7] CPU stress + heat test (60 sec)"
if (-not (Go $doStress)) { Add-R 'CPU' 'Stress test' 'Skipped' 'SKIP' } else {
Write-Host "   Running CPU at 100% for 60 seconds (plug in the charger for best result)..."
$sb = { $w = @(0, 0, 0, 0, 0, 0); $st = [DateTime]::UtcNow
        while ($true) { $el = ([DateTime]::UtcNow - $st).TotalSeconds; if ($el -ge 60) { break }
                        for ($q = 0; $q -lt 20000; $q++) { $x = [math]::Sqrt($q) }; $w[[int][math]::Floor($el / 10)]++ }
        , $w }
$jobs = 1..[Environment]::ProcessorCount | ForEach-Object { Start-Job -ScriptBlock $sb }
$temps = @()
for ($s = 60; $s -gt 0; $s -= 10) {
    Write-Host "   ...$s s   (press 0 to stop)"
    for ($q0 = 0; $q0 -lt 20; $q0++) { Start-Sleep -Milliseconds 500; if (Test-Stop) { break } }
    if ($global:LcStop) { $jobs | Stop-Job; break }
    $tz = Get-CimInstance -Namespace root\wmi -ClassName MSAcpi_ThermalZoneTemperature | ForEach-Object { [math]::Round($_.CurrentTemperature / 10 - 273.15) }
    if ($tz) { $temps += ($tz | Measure-Object -Maximum).Maximum }
}
if ($global:LcStop) { $jobs | Remove-Job -Force; Add-R 'CPU' 'Stress test' 'Stopped (pressed 0)' 'SKIP' } else {
$win = @(0, 0, 0, 0, 0, 0)
foreach ($r1 in @($jobs | Wait-Job | Receive-Job)) { for ($q = 0; $q -lt 6; $q++) { $win[$q] += $r1[$q] } }
$jobs | Remove-Job -Force
$score = ($win | Measure-Object -Sum).Sum
Add-R 'CPU' 'Stress test 60s' 'Finished, no shutdown' 'PASS' 'ម៉ាស៊ីនមិនដាច់ពេលធ្វើការខ្លាំង'
Add-R 'CPU' 'Benchmark score' $score 'INFO' 'ពិន្ទុខ្ពស់ = លឿន (ប្រៀបធៀបរវាង Laptop)'
if ($win[0] -gt 0) {
    $ratio = [math]::Round(($win[5] + $win[4]) / ($win[0] + $win[1]) * 100)
    if ($ratio -ge 85)     { Add-R 'CPU' 'Thermal throttling' "Speed kept $ratio %" 'PASS' 'Fan/កំដៅល្អ' }
    elseif ($ratio -ge 70) { Add-R 'CPU' 'Thermal throttling' "Speed dropped to $ratio %" 'WARN' 'ល្បឿនធ្លាក់ពេលក្តៅ - គួរសម្អាត fan/ដាក់ thermal paste' }
    else                   { Add-R 'CPU' 'Thermal throttling' "Speed dropped to $ratio %" 'FAIL' 'ក្តៅខ្លាំង ល្បឿនធ្លាក់ច្រើន - fan ឬ heatsink មានបញ្ហា' }
}
if ($temps.Count) {
    $tmax = ($temps | Measure-Object -Maximum).Maximum
    if ($tmax -lt 90) { Add-R 'CPU' 'Max temperature' "$tmax C" 'PASS' } else { Add-R 'CPU' 'Max temperature' "$tmax C" 'WARN' 'ក្តៅខ្លាំង' }
}
}
}


}


# =====================================================================
#  BATTERY LIFE TEST (1 minute on battery)
# =====================================================================
if (Go $doBatLife) {
    Step "[BATTERY LIFE] 1-minute battery life test"
    $bst0 = Get-CimInstance -Namespace root\wmi -ClassName BatteryStatus | Select-Object -First 1
    if (-not $bst0) { Add-R 'Battery' 'Battery life test' 'No battery found' 'FAIL' 'រកមិនឃើញថ្ម' }
    else {
        if ($bst0.PowerOnline) {
            Write-Host "   UNPLUG the charger now (waiting up to 60 s)..." -ForegroundColor Yellow
            for ($w8 = 0; $w8 -lt 30; $w8++) {
                Start-Sleep 2
                $bst0 = Get-CimInstance -Namespace root\wmi -ClassName BatteryStatus | Select-Object -First 1
                if (-not $bst0.PowerOnline) { break }
            }
        }
        if ($bst0.PowerOnline) { Add-R 'Battery' 'Battery life test' 'Charger still plugged in' 'SKIP' 'ត្រូវដកឆ្នាំងសាកដើម្បីតេស្ត' }
        else {
            $fullCap = (Get-CimInstance -Namespace root\wmi -ClassName BatteryFullChargedCapacity | Select-Object -First 1).FullChargedCapacity
            $cap0 = [double]$bst0.RemainingCapacity
            $rates = @()
            Write-Host "   Measuring power use for 60 seconds - keep screen on, do not use the laptop..."
            for ($t5 = 0; $t5 -lt 12; $t5++) {
                for ($q0 = 0; $q0 -lt 10; $q0++) { Start-Sleep -Milliseconds 500; if (Test-Stop) { break } }
                if ($global:LcStop) { break }
                $bs5 = Get-CimInstance -Namespace root\wmi -ClassName BatteryStatus | Select-Object -First 1
                if ($bs5.DischargeRate -gt 0) { $rates += [double]$bs5.DischargeRate }
                Write-Host ("   ...{0} s  {1:N1} W" -f (($t5 + 1) * 5), ($bs5.DischargeRate / 1000))
            }
            $cap1 = [double]$bs5.RemainingCapacity
            $rate = if ($global:LcStop -and $rates.Count -lt 2) { 0 } elseif ($rates.Count) { ($rates | Measure-Object -Average).Average } else { ($cap0 - $cap1) * 60 }
            if ($rate -gt 0) {
                $hNow  = [math]::Round($cap1 / $rate, 1)
                $hFull = if ($fullCap) { [math]::Round($fullCap / $rate, 1) } else { $null }
                $K.BatLife = $hFull
                Add-R 'Battery' 'Power use (idle, screen on)' ("{0:N1} W" -f ($rate / 1000))
                $pctNow = [int]([double]$bs5.RemainingCapacity * 100 / [math]::Max([double]$fullCap, 1))
                $txt = "Full charge ~{0} h  |  Now ({1}%) ~{2} h" -f $hFull, $pctNow, $hNow
                if ($hFull -ge 6)     { Add-R 'Battery' 'Battery life (light use)' $txt 'PASS' 'ថ្មប្រើបានយូរ' }
                elseif ($hFull -ge 3) { Add-R 'Battery' 'Battery life (light use)' $txt 'WARN' 'ថ្មប្រើបានមធ្យម' }
                else                  { Add-R 'Battery' 'Battery life (light use)' $txt 'FAIL' 'ថ្មប្រើបានខ្លី - ស្នើប្តូរថ្ម' }
                Write-Host "   Plug the charger back in." -ForegroundColor Yellow
            } else { Add-R 'Battery' 'Battery life test' 'Could not measure' 'SKIP' 'Windows មិនផ្តល់ទិន្នន័យថ្ម' }
        }
    }
}

# =====================================================================
#  EXCEL BIG-DATA TEST (real Excel, via COM automation)
# =====================================================================
if (Go $doExcel) {
    Step "[EXCEL] Big-data test in real Microsoft Excel"
    Write-Host "   Excel limit: 1,048,576 rows x 16,384 columns per sheet." -ForegroundColor DarkGray
    if (-not (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe')) {
        Add-R 'Excel Test' 'Excel' 'Not installed' 'SKIP' 'មិនមាន Excel - រំលង'; $doExcel = $false
    }
    $xr = 1048576
    $xc = [int][math]::Max(5, [math]::Min(50, [math]::Floor($K.RAM * 2.0e6 / $xr)))
    $cells = [double]$xr * $xc
    Write-Host ("   Auto size for {0} GB RAM: {1:N0} rows x {2} columns" -f $K.RAM, $xr, $xc)
}
if (Go $doExcel) {
    $label = "{0:N0} x {1} ({2:N0} M cells)" -f $xr, $xc, ($cells / 1e6)
    $before = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object Id)
    Write-Host "   Running in background (up to 15 min) - press 0 to stop and send report..."
    $xjob = Start-Job -ArgumentList $xr, $xc, $stamp -ScriptBlock {
        param($xr, $xc, $stamp)
        $names = @(); $secs = @(); $fileMB = $null; $peakGB = $null; $err = $null
        $before = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object Id)
        $xl = $null; $wb = $null; $xlPid = $null
        try {
            $xl = New-Object -ComObject Excel.Application
            $xlPid = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id } | ForEach-Object Id) | Select-Object -First 1
            $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.ScreenUpdating = $false
            $wb = $xl.Workbooks.Add(); $ws = $wb.Worksheets.Item(1)
            $xl.Calculation = -4135; $xl.CalculateBeforeSave = $false
            $data = $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item($xr, $xc))
            $sw = [Diagnostics.Stopwatch]::StartNew()
            $data.Formula = '=RANDBETWEEN(1,1000000)'; $xl.Calculate()
            $names += 'Generate data'; $secs += $sw.Elapsed.TotalSeconds; $sw.Restart()
            [void]$data.Copy(); [void]$data.PasteSpecial(-4163); $xl.CutCopyMode = $false
            $names += 'Paste values'; $secs += $sw.Elapsed.TotalSeconds; $sw.Restart()
            $ws.Range($ws.Cells.Item(1, $xc + 1), $ws.Cells.Item($xr, $xc + 1)).FormulaR1C1 = "=SUM(RC1:RC$xc)"; $xl.Calculate()
            $names += 'SUM every row'; $secs += $sw.Elapsed.TotalSeconds; $sw.Restart()
            $lk = [math]::Min(5000, $xr)
            $ws.Range($ws.Cells.Item(1, $xc + 2), $ws.Cells.Item($lk, $xc + 2)).FormulaR1C1 = "=VLOOKUP(RC2,R1C1:R${xr}C2,2,FALSE)"; $xl.Calculate()
            $names += 'VLOOKUP x5000'; $secs += $sw.Elapsed.TotalSeconds; $sw.Restart()
            [void]$data.Sort($ws.Range('B1'), 1, [Type]::Missing, [Type]::Missing, 1, [Type]::Missing, 1, 2)
            $names += 'Sort'; $secs += $sw.Elapsed.TotalSeconds; $sw.Restart()
            [void]$data.AutoFilter(2, '>500000'); $ws.AutoFilterMode = $false
            $names += 'Filter'; $secs += $sw.Elapsed.TotalSeconds; $sw.Restart()
            $tmpX = Join-Path $env:TEMP "lc_excel_test_$stamp.xlsx"
            $wb.SaveAs($tmpX, 51)
            $names += 'Save .xlsx'; $secs += $sw.Elapsed.TotalSeconds
            $fileMB = [math]::Round((Get-Item $tmpX).Length / 1MB, 1)
            if ($xlPid) { $p = Get-Process -Id $xlPid; $p.Refresh(); $peakGB = [math]::Round($p.PeakWorkingSet64 / 1GB, 2) }
            Remove-Item $tmpX -Force -ErrorAction SilentlyContinue
        } catch { $err = $_.Exception.Message }
        finally {
            if ($wb) { try { $wb.Close($false) } catch {} }
            if ($xl) { try { $xl.Quit() } catch {}; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
            [GC]::Collect(); Start-Sleep 2
            if ($xlPid -and (Get-Process -Id $xlPid -ErrorAction SilentlyContinue)) { Stop-Process -Id $xlPid -Force }
        }
        [pscustomobject]@{ Kind = 'xl'; Names = $names; Secs = $secs; FileMB = $fileMB; PeakGB = $peakGB; Err = $err }
    }
    $xs = Wait-BgJob $xjob 900
    $xo = @(Receive-Job $xjob -ErrorAction SilentlyContinue | Where-Object { $_.Kind -eq 'xl' }) | Select-Object -Last 1
    Remove-Job $xjob -Force
    Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id } | Stop-Process -Force -ErrorAction SilentlyContinue
    if ($xs -ne 'done' -or -not $xo) {
        Add-R 'Excel Test' "Excel $label" "Not finished ($xs)" 'SKIP' 'តេស្ត Excel មិនបានបញ្ចប់'
        $K.XlLine = "📊 Excel $label`: ⏭ មិនបានបញ្ចប់ ($xs)"
    } elseif ($xo.Err) {
        Add-R 'Excel Test' "Excel $label" ("Error: " + $xo.Err) 'FAIL' 'Excel គាំង ឬអស់ RAM'
        $K.XlLine = "📊 Excel $label`: 🔴 មិនអាចដំណើរការ ($($xo.Err))"
    } else {
        $total = 0
        for ($ix = 0; $ix -lt @($xo.Names).Count; $ix++) { Add-R 'Excel Test' @($xo.Names)[$ix] ("{0:N1} s" -f [double]@($xo.Secs)[$ix]); $total += [double]@($xo.Secs)[$ix] }
        $spm = $total / ($cells / 1e6)
        $peakGB = $xo.PeakGB
        Add-R 'Excel Test' 'File size' "$($xo.FileMB) MB"
        if ($peakGB) {
            if ($peakGB / $K.RAM * 100 -lt 60) { Add-R 'Excel Test' 'Excel RAM used' "$peakGB GB" 'PASS' 'RAM គ្រប់គ្រាន់' }
            else { Add-R 'Excel Test' 'Excel RAM used' "$peakGB GB" 'WARN' 'RAM ជិតពេញ - គួរបន្ថែម RAM' }
        }
        if ($spm -le 4)      { $xst = 'PASS'; $K.XlRate = '🟢 លឿន រលូន' }
        elseif ($spm -le 10) { $xst = 'WARN'; $K.XlRate = '🟠 ប្រើបាន តែយឺតបន្តិច' }
        else                 { $xst = 'FAIL'; $K.XlRate = '🔴 យឺតខ្លាំង' }
        Add-R 'Excel Test' "TOTAL $label" ("{0:N0} s  ({1:N1} s per million cells)" -f $total, $spm) $xst $K.XlRate
        $K.XlLine = "📊 Excel $label`: $($K.XlRate) - {0:N0}s, RAM {1}GB" -f $total, $peakGB
    }
}

# =====================================================================
#  BIG-DATA ENGINE TEST (1.5M+ rows, like Power Query / Power BI)
# =====================================================================
if (Go $doBig) {
    $br = 1100000; $bc = 16000; $budget = 120
    Step ("[BIG DATA] {0:N0} rows x {1:N0} columns ({2:N1} billion values) - streaming engine test" -f $br, $bc, ($br * [double]$bc / 1e9))
    $bjob = Start-Job -ArgumentList $br, $bc, $budget -ScriptBlock {
        param($br, $bc, $budget)
        Add-Type -TypeDefinition @'
using System; using System.Diagnostics; using System.Threading; using System.Threading.Tasks; using System.Collections.Generic;
public static class LcBig2 {
    public static double[] Run(int rows, int cols, double budget) {
        var sw = Stopwatch.StartNew();
        var key = new int[rows]; var rnd = new Random(1);
        for (int i = 0; i < rows; i++) key[i] = rnd.Next(1, 1000000);
        var k2 = (int[])key.Clone(); var idx = new int[rows]; for (int i = 0; i < rows; i++) idx[i] = i;
        Array.Sort(k2, idx);
        double tSort = sw.Elapsed.TotalSeconds; sw.Restart();
        var map = new Dictionary<int, int>(rows); for (int i = 0; i < rows; i++) map[key[i]] = i;
        int hit = 0; var r2 = new Random(2); for (int i = 0; i < rows; i++) { int v; if (map.TryGetValue(r2.Next(1, 1000000), out v)) hit++; }
        double tJoin = sw.Elapsed.TotalSeconds; sw.Restart();
        var total = new double[1000]; object lk = new object(); int done = 0;
        var po = new ParallelOptions(); po.MaxDegreeOfParallelism = Environment.ProcessorCount;
        Parallel.For(0, cols, po, () => new double[1000], (c, state, local) => {
            if (sw.Elapsed.TotalSeconds > budget) { state.Stop(); return local; }
            uint x = (uint)(c * 2654435761L + 12345L) | 1u;
            for (int i = 0; i < rows; i++) { x ^= x << 13; x ^= x >> 17; x ^= x << 5; local[key[i] % 1000] += (x % 1000000u); }
            Interlocked.Increment(ref done);
            return local;
        }, local => { lock (lk) { for (int g = 0; g < 1000; g++) total[g] += local[g]; } });
        double tAgg = sw.Elapsed.TotalSeconds;
        return new double[] { tSort, tJoin, tAgg, done };
    }
}
'@
        $rr = [LcBig2]::Run($br, $bc, $budget)
        [pscustomobject]@{ Kind = 'big'; R = $rr }
    }
    try {
        Write-Host "   Sort + lookup + group/SUM across all columns (max $budget s) - press 0 to stop..."
        $bs0 = Wait-BgJob $bjob ($budget + 120)
        $bo = @(Receive-Job $bjob -ErrorAction SilentlyContinue | Where-Object { $_.Kind -eq 'big' }) | Select-Object -Last 1
        Remove-Job $bjob -Force
        if ($bs0 -ne 'done' -or -not $bo) { throw "not finished ($bs0)" }
        $res = @($bo.R | ForEach-Object { [double]$_ })
        $colsDone = [int]$res[3]
        $vals = [double]$br * $colsDone
        $mps = $vals / [math]::Max($res[2], 0.001) / 1e6
        $fullSec = [double]$br * $bc / ($mps * 1e6)
        Add-R 'Big Data' ("Sort {0:N0} rows" -f $br) ("{0:N2} s" -f $res[0])
        Add-R 'Big Data' ("Merge / lookup {0:N0} rows" -f $br) ("{0:N2} s" -f $res[1])
        Add-R 'Big Data' 'Group & SUM' ("{0:N0} of {1:N0} columns in {2:N0} s" -f $colsDone, $bc, $res[2])
        if ($mps -ge 1200)    { $bst = 'PASS'; $K.BigRate = '🟢 លឿន' }
        elseif ($mps -ge 500) { $bst = 'WARN'; $K.BigRate = '🟠 មធ្យម' }
        else                  { $bst = 'FAIL'; $K.BigRate = '🔴 យឺត' }
        $estTxt = if ($colsDone -ge $bc) { "done in {0:N0} s" -f $res[2] } else { "full data ~{0:N0} min" -f ($fullSec / 60) }
        Add-R 'Big Data' 'Speed' ("{0:N0} million values/s - {1}" -f $mps, $estTxt) $bst ($K.BigRate + ' - Power Query / Power BI / data > 1M rows')
        $K.BigLine = "🧮 Big Data {0:N0} x {1:N0}: {2} - {3:N0} M values/s ({4})" -f $br, $bc, $K.BigRate, $mps, $estTxt
    } catch {
        if ($global:LcStop -or "$($_.Exception.Message)" -match 'not finished') {
            Add-R 'Big Data' 'Engine test' ("$($_.Exception.Message)") 'SKIP' 'មិនបានបញ្ចប់'
            $K.BigLine = "🧮 Big Data: ⏭ មិនបានបញ្ចប់"
        } else {
            Add-R 'Big Data' 'Engine test' ("Error: " + $_.Exception.Message) 'FAIL' 'អស់ RAM / Error'
            $K.BigLine = "🧮 Big Data: 🔴 Error"
        }
    }
}

# =====================================================================
#  PERFORMANCE PROFILE: design / video / gaming / engineering
# =====================================================================
if (Go $doPerf) {
    Step "[PERF] Performance profile: GPU, disk speed, memory speed"
    $onAC = (Get-CimInstance Win32_Battery | Select-Object -First 1).BatteryStatus -eq 2
    if (-not $onAC -and (Get-CimInstance Win32_Battery)) { Write-Host "   TIP: plug in the charger - laptops run slower on battery." -ForegroundColor Yellow }

    # --- GPU ---
    $vram = @{}
    Get-ItemProperty 'HKLM:\SYSTEM\ControlSet001\Control\Class\{4d36e968-e325-11ce-bfc1-08002be10318}\0*' -ErrorAction SilentlyContinue | ForEach-Object {
        $m = $_.'HardwareInformation.qwMemorySize'
        if ($m -and $_.DriverDesc) { $vram[$_.DriverDesc] = [math]::Round([double]$m / 1GB, 1) }
    }
    function Get-GpuTier($n) {
        if ($n -match 'RTX\s*(40[89]0|50[89]0|3080 Ti|5000 Ada|4000 Ada|3500 Ada)') { return 5 }
        if ($n -match 'RTX\s*(4070|5070|3080|3070|2080|A5000|A4000|A3000)')       { return 4 }
        if ($n -match 'RTX\s*(4060|5060|4050|5050|3060|2070|2060|A2000|A1000|2000 Ada)|RX\s*(7600|7700|6700|6800|6850)|Arc\s*A7') { return 3 }
        if ($n -match 'RTX\s*(3050|2050|A500)|GTX\s*16|GTX\s*10[67]0|RX\s*(6500|6550|6600|5500|5600)|Arc\s*A[35]|T(550|600|1000|1200)|Quadro|Radeon\s*(8\d0M|7\d0M|680M|8060S|8050S)') { return 2 }
        if ($n -match 'Iris|Arc|MX\s*\d|Radeon\s*(Graphics|6\d0M)|GTX\s*10[35]0') { return 1 }
        return 0
    }
    $gpuBest = $null; $gTier = 0; $gVram = 0
    foreach ($g in @(Get-CimInstance Win32_VideoController)) {
        $t = Get-GpuTier $g.Name
        $vr = $vram[$g.Name]
        Add-R 'Graphics' $g.Name ("Driver {0} | VRAM {1} GB | {2}x{3} @ {4} Hz" -f $g.DriverVersion, $vr, $g.CurrentHorizontalResolution, $g.CurrentVerticalResolution, $g.CurrentRefreshRate)
        if ($g.CurrentRefreshRate -gt $K.Hz) { $K.Hz = [int]$g.CurrentRefreshRate }
        if ($t -ge $gTier) { $gTier = $t; $gpuBest = $g.Name; $gVram = $vr }
    }
    $tierTxt = @{ 0 = 'Integrated basic'; 1 = 'Integrated good'; 2 = 'Entry gaming / design'; 3 = 'Mid gaming (RTX 4050-4060 class)'; 4 = 'High gaming (RTX 4070 class)'; 5 = 'Ultra (RTX 4080-4090 class)' }
    $K.GPU = $gpuBest; $K.GTier = $gTier
    $gst = if ($gTier -ge 3) { 'PASS' } elseif ($gTier -ge 1) { 'INFO' } else { 'WARN' }
    Add-R 'Graphics' 'Best GPU class' ("$gpuBest -> " + $tierTxt[$gTier]) $gst
    if ($K.Hz -ge 120) { Add-R 'Graphics' 'Screen refresh' "$($K.Hz) Hz" 'PASS' 'ល្អសម្រាប់ Game' }
    elseif ($K.Hz)     { Add-R 'Graphics' 'Screen refresh' "$($K.Hz) Hz" 'INFO' '60Hz - ធម្មតា មិនល្អសម្រាប់ Game លឿន' }

    # --- CPU tier ---
    $cpuN = $K.CPU; $thr = $K.Threads
    $hClass = $cpuN -match '\d{4,5}(H|HX|HS|HK)\b|Ultra \d+ \d{3}H'
    if (($thr -ge 16 -and $hClass) -or $K.Cores -ge 14) { $cTier = 3 }
    elseif ($thr -ge 12 -or ($K.Cores -ge 6 -and $hClass)) { $cTier = 2 }
    elseif ($K.Cores -ge 4) { $cTier = 1 } else { $cTier = 0 }
    $K.CTier = $cTier
    Add-R 'Performance' 'CPU class' ("$cpuN ($($K.Cores)C/$thr T) -> " + @('Basic', 'Office', 'Creator', 'Workstation')[$cTier])

    # --- Disk & memory speed (Windows built-in WinSAT) ---
    Write-Host "   Measuring SSD read/write and RAM speed (WinSAT, ~1 min)..."
    $wjob = Start-Job { (winsat disk -seq -read -drive c) -join "`n"; '#SPLIT#'; (winsat disk -seq -write -drive c) -join "`n"; '#SPLIT#'; (winsat mem) -join "`n" }
    $ws0 = Wait-BgJob $wjob 180
    $wparts = ((@(Receive-Job $wjob -ErrorAction SilentlyContinue) -join "`n") -split '#SPLIT#')
    Remove-Job $wjob -Force
    $rd = "$($wparts[0])"; $wr = "$($wparts[1])"; $mm = "$($wparts[2])"
    $rMB = if ($rd -match 'Sequential.*?Read\s+([\d\.]+)\s*MB/s') { [double]$matches[1] } else { $null }
    $wMB = if ($wr -match 'Sequential.*?Write\s+([\d\.]+)\s*MB/s') { [double]$matches[1] } else { $null }
    $mMB = if ($mm -match 'Memory Performance\s+([\d\.]+)\s*MB/s') { [double]$matches[1] } else { $null }
    if ($rMB) {
        $dst = if ($rMB -ge 1500) { 'PASS' } elseif ($rMB -ge 400) { 'INFO' } else { 'WARN' }
        $dn  = if ($rMB -ge 1500) { 'NVMe លឿន - ល្អសម្រាប់ Video' } elseif ($rMB -ge 400) { 'SATA SSD - ប្រើបាន' } else { 'យឺត (HDD?) - ប្តូរ NVMe SSD' }
        Add-R 'Performance' 'SSD speed' ("Read {0:N0} MB/s | Write {1:N0} MB/s" -f $rMB, $wMB) $dst $dn
        $K.Disk = $rMB
    } else { Add-R 'Performance' 'SSD speed' 'Not measured (run as Admin)' 'SKIP' }
    if ($mMB) { Add-R 'Performance' 'RAM speed' ("{0:N0} MB/s" -f $mMB) }
    $ramSlots = @(Get-CimInstance Win32_PhysicalMemory).Count
    if ($ramSlots -eq 1) { Add-R 'Performance' 'RAM channel' 'Single channel (1 stick)' 'WARN' 'RAM 1 បន្ទះ - ដាក់ 2 បន្ទះ (dual channel) ឱ្យ GPU/Game លឿនជាង' }
    elseif ($ramSlots -ge 2) { Add-R 'Performance' 'RAM channel' 'Dual channel' 'PASS' }

    # --- Use-case ratings ---
    $ram = $K.RAM; $gt = $gTier; $ct = $cTier
    function Rate($good, $ok) { if ($good) { 2 } elseif ($ok) { 1 } else { 0 } }
    $uses = [ordered]@{
        'Office / Excel'                       = Rate ($ct -ge 1 -and $ram -ge 15) ($ram -ge 7)
        'Photo (Photoshop / Lightroom)'        = Rate ($ct -ge 2 -and $ram -ge 15 -and $gt -ge 1) ($ct -ge 1 -and $ram -ge 7)
        'Graphic design (Illustrator / Corel)' = Rate ($ct -ge 1 -and $ram -ge 15) ($ram -ge 7)
        'Video 1080p (Premiere / CapCut)'      = Rate ($ct -ge 2 -and $ram -ge 15 -and $gt -ge 1) ($ct -ge 1 -and $ram -ge 7)
        'Video 4K (Premiere / DaVinci)'        = Rate ($ct -ge 3 -and $ram -ge 31 -and $gt -ge 3) ($ct -ge 2 -and $ram -ge 15 -and $gt -ge 2)
        '3D / CAD (AutoCAD / SketchUp / Blender)' = Rate ($ct -ge 2 -and $ram -ge 15 -and $gt -ge 3) ($ram -ge 15 -and $gt -ge 2)
        'IT / Dev (VM, Docker, coding)'        = Rate ($ct -ge 2 -and $ram -ge 31) ($ct -ge 1 -and $ram -ge 15)
        'Light games (LoL, Valorant, CS2, Dota 2)' = Rate ($gt -ge 2) ($gt -ge 1)
        'AAA games (GTA V, PUBG, Cyberpunk)'   = Rate ($gt -ge 4 -and $ram -ge 15) ($gt -ge 3)
        'Streaming (OBS)'                      = Rate ($ct -ge 2 -and $gt -ge 3) ($ct -ge 2 -and $gt -ge 1)
    }
    $icon = @{ 2 = '🟢 រលូន'; 1 = '🟠 ប្រើបាន (កំណត់ setting ទាប)'; 0 = '🔴 មិនណែនាំ' }
    $stm  = @{ 2 = 'PASS'; 1 = 'WARN'; 0 = 'FAIL' }
    $K.Uses = @()
    foreach ($u in $uses.Keys) { Add-R 'Use case' $u $icon[$uses[$u]] 'INFO'; $K.Uses += "  $($icon[$uses[$u]].Substring(0,2)) $u" }

    # --- Professional recommendations ---
    $K.PerfTips = @()
    if ($gt -lt 3) { $K.PerfTips += 'Game ធំ / 3D: ត្រូវការ GPU RTX 4050-4060 ឡើង (ឧ. Lenovo LOQ, Legion 5, ThinkPad P16s)' }
    if ($ram -lt 15) { $K.PerfTips += 'Design/Video: RAM យ៉ាងតិច 16GB (Video 4K = 32GB)' }
    if ($ramSlots -eq 1) { $K.PerfTips += 'ដាក់ RAM 2 បន្ទះ (dual channel) ឱ្យ Game/Graphic លឿន 20-40%' }
    if ($K.Disk -and $K.Disk -lt 1500) { $K.PerfTips += 'Video editing: ប្រើ NVMe SSD (>1500 MB/s)' }
    if ($K.Hz -and $K.Hz -lt 120 -and $gt -ge 3) { $K.PerfTips += 'Gaming: អេក្រង់ 144Hz ល្អជាង 60Hz' }
    if ($ct -le 1) { $K.PerfTips += 'CPU ប្រភេទ U (low power) - Render/Export Video យឺត; ជ្រើស CPU ប្រភេទ H/HX' }
    $K.PerfTips += 'ឧបករណ៍តេស្តជំនាញ: Cinebench 2024 (CPU), 3DMark Time Spy (GPU), CrystalDiskMark (SSD), HWiNFO64 (កំដៅ)'
}

# ---------------------------------------------------------------------
# KHMER SUMMARY + REPORT
if ($global:LcStop) { Add-R 'System' 'Stopped early' 'Pressed 0' 'SKIP' 'បានបញ្ឈប់ដោយចុច 0 - Report មានតែតេស្តដែលបានធ្វើរួច' }
$fails = @($R | Where-Object St -eq 'FAIL')
$warns = @($R | Where-Object St -eq 'WARN')
$skips = @($R | Where-Object St -eq 'SKIP')
$pass  = @($R | Where-Object St -eq 'PASS').Count
if ($fails.Count -gt 0)     { $verdict = '🔴 មានបញ្ហា - កុំទិញ ឬស្នើជួសជុល/តថ្លៃមុន'; $vc = '#c62828' }
elseif ($warns.Count -gt 0) { $verdict = '🟠 អាចទិញបាន - តែមានចំណុចត្រូវពិនិត្យ'; $vc = '#ef6c00' }
else                        { $verdict = '🟢 ល្អ - អាចទិញបាន'; $vc = '#2e7d32' }

$kh = @{ 'Excel Test'='Excel test'; 'Big Data'='Big data'; Graphics='GPU'; Performance='ល្បឿន'; 'Use case'='Use case'; System='ព័ត៌មាន'; CPU='CPU'; RAM='RAM'; Battery='ថ្ម'; Storage='SSD'; Display='អេក្រង់'; Network='Wi-Fi/Bluetooth';
         Devices='កាមេរ៉ា/សំឡេង'; Windows='Windows'; Excel='Excel'; BIOS='BIOS'; Input='Keyboard/Touchpad'; Ports='រន្ធ USB/HDMI'; Body='តួម៉ាស៊ីន' }
$goodCats = @()
foreach ($g in ($R | Group-Object Cat)) {
    $sts = $g.Group | ForEach-Object St
    if (($sts -contains 'PASS') -and -not ($sts -contains 'FAIL') -and -not ($sts -contains 'WARN')) { $goodCats += $kh[$g.Name] }
}

# Excel readiness (50,000 rows)
if ($K.RAM -ge 15 -and $K.Cores -ge 4 -and $K.Excel -ne '32') { $xlFit = '🟢 ល្អខ្លាំង' }
elseif ($K.RAM -ge 7)                                        { $xlFit = '🟠 មធ្យម - គួរបន្ថែម RAM ឱ្យដល់ 16GB' }
else                                                         { $xlFit = '🔴 មិនគ្រប់គ្រាន់' }

$tips = @()
if ($K.RAM -lt 15)                 { $tips += 'បន្ថែម RAM ឱ្យដល់ 16GB (ប្រហែល $20-40)' }
if ($K.Bat -and $K.Bat -lt 80)     { $tips += 'ថ្មខ្សោយ - ស្នើប្តូរថ្ម ឬតថ្លៃ' }
if ($K.Excel -eq '32')             { $tips += 'ដំឡើង Office 64-bit' }
if ($K.Excel -eq 'none')           { $tips += 'ស្នើអ្នកលក់ដំឡើង Excel/Office' }
if ($K.Win -and $K.Win -notmatch 'Windows 11') { $tips += 'ដំឡើង Windows 11' }
if ($K.CFree -ne $null -and $K.CFree -lt 20) { $tips += 'Drive C: ជិតពេញ - សម្អាត ឬប្តូរ SSD ធំ' }
if ($fails.Count -gt 0)            { $tips += 'ស្នើអ្នកលក់ជួសជុលចំណុច ❌ មុនទិញ ឬតថ្លៃ' }
if ($K.PerfTips) { $tips += $K.PerfTips }
if ($tips.Count -eq 0)             { $tips += 'ម៉ាស៊ីនល្អ អាចទិញ/ប្រើបាន' }

$batTxt = if (-not $doBuy) { '' } elseif ($K.Bat) { "ថ្ម $($K.Bat)%" + $(if ($K.Cyc -ne $null) { " ($($K.Cyc) cycles)" } else { '' }) } else { 'ថ្ម: រកមិនឃើញ' }
$L = New-Object System.Collections.Generic.List[string]
$L.Add('📋 របាយការណ៍ពិនិត្យ Laptop  ' + (Get-Date -Format 'yyyy-MM-dd HH:mm'))
$L.Add("🖥 $($K.Model)  |  S/N: $($K.Serial)")
$L.Add("⚙️ $($K.CPU) ($($K.Cores) core)  |  RAM $($K.RAM)GB  |  SSD $($K.SSD)")
if ($K.Win) { $L.Add("🔋 $batTxt  |  $($K.Win)") }
if ($K.GPU) { $L.Add("🎮 GPU: $($K.GPU)") }
if ($K.BatLife) { $L.Add("⏱ ថ្មប្រើបានប្រហែល $($K.BatLife) ម៉ោង (ប្រើស្រាល, សាកពេញ)") }
$L.Add('━━━━━━━━━━━━━━')
$L.Add("សរុប: $verdict")
$L.Add("PASS $pass · WARN $($warns.Count) · FAIL $($fails.Count)")
$L.Add('')
if ($goodCats.Count) { $L.Add('✅ ល្អ: ' + ($goodCats -join ', ')) }
if ($warns.Count) { $L.Add('⚠️ គួរពិនិត្យ:'); foreach ($x in $warns) { $L.Add("  • $($x.Item): $($x.Note)") } }
if ($fails.Count) { $L.Add('❌ បញ្ហា:');     foreach ($x in $fails) { $L.Add("  • $($x.Item): $($x.Note)") } }
if ($skips.Count) { $L.Add('⏭ មិនទាន់តេស្ត: ' + (($skips | ForEach-Object Item) -join ', ')) }
if ($doDev) { $L.Add('👁 ពិនិត្យដោយភ្នែក: អេក្រង់ (ចំណុចខូច), គ្រាប់ Keyboard, Hinge, តួ, ថ្មប៉ោង') }
$L.Add('')
$L.Add("📊 Excel (spec): $xlFit")
if ($K.XlLine)  { $L.Add($K.XlLine) }
if ($K.BigLine) { $L.Add($K.BigLine) }
if ($K.Uses)    { $L.Add(''); $L.Add('🎯 សមត្ថភាពប្រើប្រាស់:'); foreach ($u in $K.Uses) { $L.Add($u) } }
$L.Add('💡 ណែនាំ:'); foreach ($t in $tips) { $L.Add("  • $t") }
$summary = $L -join "`r`n"

$utf8 = New-Object System.Text.UTF8Encoding($false)
[IO.File]::WriteAllText("$out\SUMMARY.txt", $summary, $utf8)

$enc = { param($s) [System.Net.WebUtility]::HtmlEncode("$s") }
$color = @{ PASS = '#2e7d32'; WARN = '#ef6c00'; FAIL = '#c62828'; INFO = '#546e7a'; SKIP = '#9e9e9e' }
$rowsHtml = foreach ($row in $R) {
    "<tr><td>$(& $enc $row.Cat)</td><td>$(& $enc $row.Item)</td><td>$(& $enc $row.Value)</td><td><b style='color:$($color[$row.St])'>$($row.St)</b></td><td>$(& $enc $row.Note)</td></tr>"
}
$sumHtml = (($L | ForEach-Object { & $enc $_ }) -join '<br>')
$html = @"
<!DOCTYPE html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Laptop Check Report</title>
<style>body{font-family:'Khmer UI','Leelawadee UI','Segoe UI',sans-serif;margin:0;background:#eceff1;color:#222}
.w{max-width:900px;margin:auto;padding:16px}.card{background:#fff;border-radius:12px;padding:18px;margin:12px 0;box-shadow:0 1px 4px #0002}
.v{border-left:8px solid $vc;font-size:16px;line-height:1.9}
table{border-collapse:collapse;width:100%}td,th{border:1px solid #ddd;padding:6px;font-size:13px;vertical-align:top}
th{background:#263238;color:#fff;text-align:left}tr:nth-child(even){background:#f6f6f6}summary{cursor:pointer;font-weight:bold}</style></head><body><div class="w">
<h2>Laptop Check Report</h2>
<div class="card v">$sumHtml</div>
<div class="card"><details><summary>លម្អិតទាំងអស់ (Full details)</summary><br>
<table><tr><th>Category</th><th>Item</th><th>Result</th><th>Status</th><th>Note</th></tr>
$($rowsHtml -join "`n")
</table></details>
<p><a href="battery-report.html">Battery report (full)</a></p></div>
</div></body></html>
"@
[IO.File]::WriteAllText("$out\REPORT.html", $html, $utf8)
$R | Export-Csv -Path "$out\report.csv" -NoTypeInformation -Encoding UTF8
Set-Clipboard -Value $summary
Start-Process "$out\REPORT.html"

& $SendTG

Write-Host ""
Write-Host "DONE. Report folder: $out" -ForegroundColor Green
Write-Host "Khmer summary is in SUMMARY.txt (and copied to clipboard - paste into Claude/Telegram)." -ForegroundColor Green
