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
function Ask($cat, $item, $question, $failNote) {
    $a = Read-Host "   $question  (Y = yes / N = no / Enter = skip)"
    if ($a -match '^[Yy]') { Add-R $cat $item 'Tested OK' 'PASS' }
    elseif ($a -match '^[Nn]') { Add-R $cat $item 'Problem found' 'FAIL' $failNote }
    else { Add-R $cat $item 'Not tested' 'SKIP' 'មិនទាន់តេស្ត' }
}

Clear-Host
Write-Host "==============================================" -ForegroundColor Green
Write-Host "            LAPTOP CHECK PRO" -ForegroundColor Green
Write-Host "==============================================" -ForegroundColor Green
Write-Host "Report folder: $out"
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $isAdmin) { Write-Host "WARNING: not Administrator - SSD/BIOS checks may be limited." -ForegroundColor Yellow }

# ---------------------------------------------------------------------
Step "[1/9] Spec check: model, CPU, RAM"
$cs   = Get-CimInstance Win32_ComputerSystem
$csp  = Get-CimInstance Win32_ComputerSystemProduct
$bios = Get-CimInstance Win32_BIOS
$serial = "$($bios.SerialNumber)".Trim()
$K.Model = "$($csp.Version)"; $K.Serial = $serial
Add-R 'System' 'Brand' $cs.Manufacturer
Add-R 'System' 'Model' ("{0}  ({1})" -f $csp.Version, $csp.Name) 'INFO' 'ត្រូវដូចក្នុង Quote'
Add-R 'System' 'Serial Number' $serial 'INFO' 'ដាក់ក្នុង pcsupport.lenovo.com ដើម្បីមើល spec ដើម និងការធានា'
Add-R 'System' 'BIOS version' ("{0}  ({1})" -f $bios.SMBIOSBIOSVersion, $bios.ReleaseDate)

$cpu = Get-CimInstance Win32_Processor | Select-Object -First 1
$cpuName = ($cpu.Name -replace '\s+', ' ').Trim()
$K.CPU = ($cpuName -replace '\(R\)|\(TM\)|CPU|@.*|\d+th Gen ','' -replace '\s+',' ').Trim(); $K.Cores = $cpu.NumberOfCores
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

# ---------------------------------------------------------------------
Step "[2/9] Battery report"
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
    Add-R 'Battery' 'Charge now' ("{0} %  - {1}" -f $wb.EstimatedChargeRemaining, $chg) 'INFO' 'ដោត/ដក charger ដើម្បីតេស្ត'
}

# ---------------------------------------------------------------------
Step "[3/9] SSD / storage health"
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

# ---------------------------------------------------------------------
Step "[4/9] Screen, Wi-Fi, Bluetooth, camera, audio, drivers"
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
$bad = @(Get-PnpDevice -PresentOnly | Where-Object { $_.Status -ne 'OK' -and $_.Status -ne 'Unknown' })
if ($bad.Count -eq 0) { Add-R 'Devices' 'Driver errors' 'None' 'PASS' 'Driver គ្រប់គ្រាន់' }
else { Add-R 'Devices' 'Driver errors' (($bad | ForEach-Object FriendlyName) -join '; ') 'WARN' 'មានឧបករណ៍ខ្វះ driver ឬខូច' }

# ---------------------------------------------------------------------
Step "[5/9] Windows, activation, Excel (please wait ~20 sec)"
$os = Get-CimInstance Win32_OperatingSystem
$K.Win = $os.Caption -replace 'Microsoft ', ''
if ($os.Caption -match 'Windows 11') { Add-R 'Windows' 'Version' ("{0} (build {1})" -f $os.Caption, $os.BuildNumber) 'PASS' }
else { Add-R 'Windows' 'Version' ("{0} (build {1})" -f $os.Caption, $os.BuildNumber) 'WARN' 'Windows 10 ឈប់ support ហើយ - ស្នើដំឡើង Windows 11' }
$lic = @(Get-CimInstance SoftwareLicensingProduct -Filter "ApplicationID='55c92734-d682-4d71-983e-d6ec3f16059f' AND PartialProductKey IS NOT NULL")
if ($lic | Where-Object { $_.LicenseStatus -eq 1 }) { Add-R 'Windows' 'Activation' 'Activated' 'PASS' 'Windows មាន license' }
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

# ---------------------------------------------------------------------
Step "[6/9] BIOS security (Lenovo)"
$pw = Get-CimInstance -Namespace root\wmi -ClassName Lenovo_BiosPasswordSettings
if ($pw) {
    if ($pw.PasswordState -eq 0) { Add-R 'BIOS' 'BIOS password' 'None' 'PASS' 'គ្មាន password' }
    else { Add-R 'BIOS' 'BIOS password' "Set (state $($pw.PasswordState))" 'FAIL' 'មាន BIOS password - ត្រូវឱ្យអ្នកលក់ដោះមុនទិញ' }
} else { Add-R 'BIOS' 'BIOS password' 'Cannot read' 'SKIP' 'ចុច F1 ពេលបើកម៉ាស៊ីនដើម្បីពិនិត្យ' }
$ct = Get-CimInstance -Namespace root\wmi -ClassName Lenovo_BiosSetting | Where-Object { $_.CurrentSetting -match 'Computrace|Absolute' }
if ($ct) { Add-R 'BIOS' 'Anti-theft module' (($ct | ForEach-Object CurrentSetting) -join '; ') 'INFO' }

# ---------------------------------------------------------------------
Step "[7/9] CPU stress + heat test (60 sec)"
$ans = Read-Host "   Run 60-second stress test? Plug in the charger first. (Y/N)"
if ($ans -match '^[Yy]') {
    $sb = { $end = [DateTime]::UtcNow.AddSeconds(60); $cnt = 0
            while ([DateTime]::UtcNow -lt $end) { for ($k = 0; $k -lt 20000; $k++) { $x = [math]::Sqrt($k) }; $cnt++ }; $cnt }
    $jobs = 1..[Environment]::ProcessorCount | ForEach-Object { Start-Job -ScriptBlock $sb }
    for ($s = 65; $s -gt 0; $s -= 5) { Write-Host "   running... $s sec (touch the keyboard area: it should be warm, not burning)"; Start-Sleep 5 }
    $score = (($jobs | Wait-Job | Receive-Job) | Measure-Object -Sum).Sum
    $jobs | Remove-Job -Force
    Add-R 'CPU' 'Stress test 60s' 'Finished, no shutdown' 'PASS'
    Add-R 'CPU' 'Benchmark score' $score 'INFO' 'ពិន្ទុខ្ពស់ = លឿន (ប្រៀបធៀបរវាង Laptop ដែលតេស្តដោយ file នេះ)'
    Ask 'CPU' 'Heat & fan' 'Fan works and laptop NOT too hot?' 'ក្តៅខ្លាំង ឬ fan មានបញ្ហា'
} else { Add-R 'CPU' 'Stress test' 'Skipped' 'SKIP' }

# ---------------------------------------------------------------------
Step "[8/9] Guided manual tests"
$screenHtml = @'
<!DOCTYPE html><html><head><meta charset="utf-8"><title>Screen Test</title>
<style>html,body{margin:0;height:100%;cursor:pointer;font-family:Segoe UI,sans-serif}
#t{position:fixed;top:40%;width:100%;text-align:center;font-size:26px;color:#888}</style></head>
<body><div id="t">Click to go full screen. Click / Space = next color. Esc = exit.<br>Look for dead pixels, bright spots, lines or yellow patches.</div>
<script>
var c=['#ffffff','#000000','#ff0000','#00ff00','#0000ff','#808080','#ffff00'],i=-1,t=document.getElementById('t');
function nx(){if(!document.fullscreenElement){document.documentElement.requestFullscreen();}i=(i+1)%c.length;document.body.style.background=c[i];t.style.display='none';}
document.addEventListener('click',nx);document.addEventListener('keydown',function(e){if(e.code=='Space'||e.code=='ArrowRight'){e.preventDefault();nx();}});
</script></body></html>
'@
$kbHtml = @'
<!DOCTYPE html><html><head><meta charset="utf-8"><title>Keyboard Test</title>
<style>body{font-family:Segoe UI,sans-serif;background:#1e1e1e;color:#eee;padding:16px}
.r{display:flex;flex-wrap:wrap;margin:4px 0}.k{min-width:44px;padding:8px 6px;margin:2px;border:1px solid #555;border-radius:6px;text-align:center;font-size:13px;background:#333}
.k.on{background:#2e9e44;border-color:#5f5}#s{font-size:20px;margin:10px 0}</style></head><body>
<h2>Keyboard Test</h2><div>Press every key. Keys turn GREEN when they work. (Win and Fn keys may not show - test Fn+Space for backlight.)</div>
<div id="s"></div><div id="kb"></div>
<script>
var rows=[
'Escape F1 F2 F3 F4 F5 F6 F7 F8 F9 F10 F11 F12 Home End Insert Delete',
'Backquote Digit1 Digit2 Digit3 Digit4 Digit5 Digit6 Digit7 Digit8 Digit9 Digit0 Minus Equal Backspace',
'Tab KeyQ KeyW KeyE KeyR KeyT KeyY KeyU KeyI KeyO KeyP BracketLeft BracketRight Backslash',
'CapsLock KeyA KeyS KeyD KeyF KeyG KeyH KeyJ KeyK KeyL Semicolon Quote Enter',
'ShiftLeft KeyZ KeyX KeyC KeyV KeyB KeyN KeyM Comma Period Slash ShiftRight',
'ControlLeft AltLeft Space AltRight ControlRight PrintScreen PageUp PageDown ArrowLeft ArrowUp ArrowDown ArrowRight',
'NumLock NumpadDivide NumpadMultiply NumpadSubtract Numpad7 Numpad8 Numpad9 NumpadAdd Numpad4 Numpad5 Numpad6 Numpad1 Numpad2 Numpad3 NumpadEnter Numpad0 NumpadDecimal'];
var kb=document.getElementById('kb'),total=0,done={};
rows.forEach(function(r){var d=document.createElement('div');d.className='r';r.split(' ').forEach(function(c){var k=document.createElement('div');k.className='k';k.id=c;k.textContent=c.replace(/^(Key|Digit)/,'').replace('Numpad','Num ');d.appendChild(k);total++;});kb.appendChild(d);});
function up(){document.getElementById('s').textContent='Working keys: '+Object.keys(done).length+' / '+total+' (numpad keys only if laptop has numpad; Num Lock ON)';}
function hit(e){e.preventDefault();var k=document.getElementById(e.code);if(k){k.className='k on';done[e.code]=1;up();}}
document.addEventListener('keydown',hit);document.addEventListener('keyup',hit);up();
</script></body></html>
'@
$screenHtml | Out-File -FilePath "$out\screen_test.html" -Encoding UTF8
$kbHtml     | Out-File -FilePath "$out\keyboard_test.html" -Encoding UTF8

Write-Host "   Opening SCREEN test in browser..." -ForegroundColor Yellow
Start-Process "$out\screen_test.html"
Ask 'Display' 'Screen test' 'Screen OK? (no dead pixels, lines, spots)' 'អេក្រង់មានចំណុចខូច/ស្នាម'

Write-Host "   Opening KEYBOARD test in browser..." -ForegroundColor Yellow
Start-Process "$out\keyboard_test.html"
Ask 'Input' 'Keyboard' 'All keys turned green?' 'Keyboard មានគ្រាប់ខូច'
Ask 'Input' 'Keyboard backlight' 'Keyboard light works? (press Fn + Space)' 'គ្មានភ្លើង Keyboard - ខុសពី Quote'
Ask 'Input' 'Touchpad & TrackPoint' 'Touchpad, red TrackPoint and click buttons work?' 'Touchpad/ប៊ូតុងខូច'

Write-Host "   Playing a sound..." -ForegroundColor Yellow
try { (New-Object Media.SoundPlayer "$env:windir\Media\tada.wav").PlaySync() } catch {}
[console]::Beep(800, 400); [console]::Beep(1200, 400)
Ask 'Devices' 'Speakers' 'Did you hear sound clearly from both speakers?' 'ឧបករណ៍បំពងសំឡេងខូច'

Write-Host "   Opening CAMERA app..." -ForegroundColor Yellow
Start-Process 'microsoft.windows.camera:'
Ask 'Devices' 'Webcam test' 'Camera shows a clear picture?' 'កាមេរ៉ាខូច'

Write-Host "   Now plug a USB stick/mouse into EVERY USB port, test HDMI, headphone jack and charger." -ForegroundColor Yellow
Ask 'Ports' 'USB / HDMI / audio / charging' 'All ports work?' 'មានរន្ធខូច'

# ---------------------------------------------------------------------
Step "[9/9] Body condition"
Ask 'Body' 'Hinges' 'Screen hinges firm (not loose, no noise)?' 'Hinge រលុង/ខូច'
Ask 'Body' 'Case' 'No cracks, missing screws, swollen battery (bottom not bulging)?' 'តួខូច ឬថ្មប៉ោង'

# ---------------------------------------------------------------------
# KHMER SUMMARY + REPORT
$fails = @($R | Where-Object St -eq 'FAIL')
$warns = @($R | Where-Object St -eq 'WARN')
$skips = @($R | Where-Object St -eq 'SKIP')
$pass  = @($R | Where-Object St -eq 'PASS').Count
if ($fails.Count -gt 0)     { $verdict = '🔴 មានបញ្ហា - កុំទិញ ឬស្នើជួសជុល/តថ្លៃមុន'; $vc = '#c62828' }
elseif ($warns.Count -gt 0) { $verdict = '🟠 អាចទិញបាន - តែមានចំណុចត្រូវពិនិត្យ'; $vc = '#ef6c00' }
else                        { $verdict = '🟢 ល្អ - អាចទិញបាន'; $vc = '#2e7d32' }

$kh = @{ System='ព័ត៌មាន'; CPU='CPU'; RAM='RAM'; Battery='ថ្ម'; Storage='SSD'; Display='អេក្រង់'; Network='Wi-Fi/Bluetooth';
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
if ($K.Win -notmatch 'Windows 11') { $tips += 'ដំឡើង Windows 11' }
if ($K.CFree -ne $null -and $K.CFree -lt 20) { $tips += 'Drive C: ជិតពេញ - សម្អាត ឬប្តូរ SSD ធំ' }
if ($fails.Count -gt 0)            { $tips += 'ស្នើអ្នកលក់ជួសជុលចំណុច ❌ មុនទិញ ឬតថ្លៃ' }
if ($tips.Count -eq 0)             { $tips += 'ម៉ាស៊ីនល្អ អាចទិញ/ប្រើបាន' }

$batTxt = if ($K.Bat) { "ថ្ម $($K.Bat)%" + $(if ($K.Cyc -ne $null) { " ($($K.Cyc) cycles)" } else { '' }) } else { 'ថ្ម: រកមិនឃើញ' }
$L = New-Object System.Collections.Generic.List[string]
$L.Add('📋 របាយការណ៍ពិនិត្យ Laptop  ' + (Get-Date -Format 'yyyy-MM-dd HH:mm'))
$L.Add("🖥 $($K.Model)  |  S/N: $($K.Serial)")
$L.Add("⚙️ $($K.CPU) ($($K.Cores) core)  |  RAM $($K.RAM)GB  |  SSD $($K.SSD)")
$L.Add("🔋 $batTxt  |  $($K.Win)")
$L.Add('━━━━━━━━━━━━━━')
$L.Add("សរុប: $verdict")
$L.Add("PASS $pass · WARN $($warns.Count) · FAIL $($fails.Count)")
$L.Add('')
if ($goodCats.Count) { $L.Add('✅ ល្អ: ' + ($goodCats -join ', ')) }
if ($warns.Count) { $L.Add('⚠️ គួរពិនិត្យ:'); foreach ($x in $warns) { $L.Add("  • $($x.Item): $($x.Note)") } }
if ($fails.Count) { $L.Add('❌ បញ្ហា:');     foreach ($x in $fails) { $L.Add("  • $($x.Item): $($x.Note)") } }
if ($skips.Count) { $L.Add('⏭ មិនទាន់តេស្ត: ' + (($skips | ForEach-Object Item) -join ', ')) }
$L.Add('')
$L.Add("📊 Excel 50,000 rows: $xlFit")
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

# Telegram: send summary + full report (automatic when a token is given)
if ($TelegramBotToken) {
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    $api = "https://api.telegram.org/bot$TelegramBotToken"
    if (-not $TelegramChatId) {
        for ($try = 0; $try -lt 3 -and -not $TelegramChatId; $try++) {
            $u = Invoke-RestMethod "$api/getUpdates"
            $chats = @()
            foreach ($x in @($u.result)) {
                if ($x.message)        { $chats += $x.message.chat }
                if ($x.my_chat_member) { $chats += $x.my_chat_member.chat }
                if ($x.channel_post)   { $chats += $x.channel_post.chat }
            }
            $grp  = @($chats | Where-Object { $_.type -in 'group', 'supergroup', 'channel' }) | Select-Object -Last 1
            $pick = if ($grp) { $grp } else { @($chats) | Select-Object -Last 1 }
            if ($pick) {
                $TelegramChatId = $pick.id
                $tgName = if ($pick.title) { $pick.title } else { $pick.first_name }
                Write-Host "   Telegram chat found: $tgName  (chat id: $TelegramChatId)" -ForegroundColor Green
                Write-Host "   Tip: add this line to your Gist to always send here:  `$TelegramChatId = '$TelegramChatId'" -ForegroundColor Green
            }
            else { Read-Host "   Telegram: in your group send /start@YourBot (or message the bot), then press Enter" | Out-Null }
        }
    }
    if ($TelegramChatId) {
        Write-Host "Sending report to Telegram..." -ForegroundColor Yellow
        $tgFile = Join-Path $out ("Report_{0}_{1}.html" -f ($K.Serial -replace '[^\w-]', ''), $stamp)
        Copy-Item "$out\REPORT.html" $tgFile -Force
        $cap = "{0} | S/N {1} | PASS {2} WARN {3} FAIL {4}" -f $K.Model, $K.Serial, $pass, $warns.Count, $fails.Count
        curl.exe -s -X POST "$api/sendMessage" -d "chat_id=$TelegramChatId" --data-urlencode "text@$out\SUMMARY.txt" | Out-Null
        curl.exe -s -X POST "$api/sendDocument" -F "chat_id=$TelegramChatId" -F "caption=$cap" -F "document=@$tgFile" | Out-Null
        curl.exe -s -X POST "$api/sendDocument" -F "chat_id=$TelegramChatId" -F "document=@$out\battery-report.html" | Out-Null
        Write-Host "Sent to Telegram: summary + full report + battery report." -ForegroundColor Green
    } else { Write-Host "Telegram: no chat found - not sent." -ForegroundColor Yellow }
}

if ($K.Serial) {
    $w = Read-Host "Open Lenovo warranty page to check original spec? (Y/N)"
    if ($w -match '^[Yy]') { Set-Clipboard -Value $K.Serial; Start-Process 'https://pcsupport.lenovo.com/warrantylookup'; Write-Host "Serial copied - paste it on the page." }
}
Write-Host ""
Write-Host "DONE. Report folder: $out" -ForegroundColor Green
Write-Host "Khmer summary is in SUMMARY.txt (and copied to clipboard - paste into Claude/Telegram)." -ForegroundColor Green
