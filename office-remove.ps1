<#
  Office removal engine for Office Custom Installer (runs as a separate, hidden PowerShell process).
  -Mode Preview : only lists what would be removed (changes nothing)
  -Mode Run     : removes the chosen parts
  Parts: -Normal     Microsoft's own uninstall of Click-to-Run Office (setup.exe /configure with <Remove All="TRUE"/>)
         -Msi        older MSI Office (2016 / 2013 / 2010) via msiexec /x
         -Force      clean-up of what is left (like Microsoft's OffScrub): Office processes, ClickToRun service,
                     Office scheduled tasks, program folders, ClickToRun registry keys, uninstall entries, shortcuts
         -Licenses   Office product keys / licences, Office KMS server settings, per-user licence tokens
         -Activators scheduled tasks left by KMS activators (only the tasks)
  Never touches documents, templates, Outlook data files or user settings.
  Output (also appended to -LogFile): TAB separated lines  INFO|ITEM|LOG|DONE.
  -FakeRoot folder : testing - files go under that folder, registry under HKCU\Software\OfficeCustomInstaller-RemoveTest;
                     processes, services, tasks, msiexec, licences and setup.exe are only reported.
#>
param([ValidateSet('Preview', 'Run')][string]$Mode = 'Preview', [switch]$Normal, [switch]$Msi, [switch]$Force, [switch]$Licenses, [switch]$Activators,
      [string]$OdtExe = '', [string]$LogFile = '', [string]$WorkDir = '', [string]$FakeRoot = '')
$ErrorActionPreference = 'Continue'
$ProgressPreference = 'SilentlyContinue'
$fake = [bool]$FakeRoot
$run = ($Mode -eq 'Run')
$OfficeAppId = '0ff1ce15-a989-479d-af46-f275c6370663'
$script:Failed = 0; $script:Removed = 0; $script:NeedRestart = $false

function Emit($type, $a, $b = '') {
  $line = "$type`t$a`t$b"
  if ($LogFile) { try { [IO.File]::AppendAllText($LogFile, $line + "`r`n", (New-Object Text.UTF8Encoding($false))) } catch { } }
  Write-Output $line
}
function Log($kind, $msg) { Emit 'LOG' $kind $msg }
function Get-FsPath($p) { if ($fake -and $p) { Join-Path $FakeRoot ($p -replace '^([A-Za-z]):', '$1') } else { $p } }
function Get-RegPath($k) { if ($fake) { 'HKCU:\Software\OfficeCustomInstaller-RemoveTest\' + ($k -replace '^(HKLM|HKCU|HKU|Registry::HKEY_USERS):\\?', '$1\') } else { $k } }

# ---------------------------------------------------------------- what is on this PC
function Get-C2R {
  $k = Get-RegPath 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration'
  if (Test-Path $k) { $c = Get-ItemProperty $k; [pscustomobject]@{ Products = "$($c.ProductReleaseIds)"; Version = "$($c.VersionToReport)"; Platform = "$($c.Platform)" } }
}
$UninstallRoots = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall'
function Get-MsiOffice {
  foreach ($r in $UninstallRoots) {
    $r2 = Get-RegPath $r; if (-not (Test-Path $r2)) { continue }
    Get-ChildItem $r2 -ErrorAction SilentlyContinue | Where-Object { $_.PSChildName -match '^\{9[0-9A-F]{7}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{6}0FF1CE\}$' } | ForEach-Object {
      $p = Get-ItemProperty $_.PSPath -ErrorAction SilentlyContinue
      if ($p.DisplayName -and $p.SystemComponent -ne 1) { [pscustomobject]@{ Code = $_.PSChildName; Name = "$($p.DisplayName)"; Version = "$($p.DisplayVersion)" } }
    }
  }
}
function Get-C2RUninstallKeys {
  foreach ($r in $UninstallRoots) {
    $r2 = Get-RegPath $r; if (-not (Test-Path $r2)) { continue }
    Get-ChildItem $r2 -ErrorAction SilentlyContinue | Where-Object { "$((Get-ItemProperty $_.PSPath -ErrorAction SilentlyContinue).UninstallString)" -match 'OfficeClickToRun\.exe' } | ForEach-Object { $_.PSPath }
  }
}
function Get-OfficeLicences {
  if ($fake) { return @() }
  $list = @()
  foreach ($cls in 'SoftwareLicensingProduct', 'OfficeSoftwareProtectionProduct') {
    try {
      $list += @(Get-CimInstance -ClassName $cls -Filter "ApplicationID='$OfficeAppId' AND PartialProductKey IS NOT NULL" -ErrorAction Stop |
        ForEach-Object { [pscustomobject]@{ Class = $cls; Id = $_.ID; Name = "$($_.Name)"; Key = "$($_.PartialProductKey)"; Kms = "$($_.KeyManagementServiceMachine)"; Obj = $_ } })
    } catch { }
  }
  $list
}
$ActivatorPattern = '(?i)kmsauto|autokms|kmspico|autopico|kms_vl_all|kms-?service|kmseldi|\baact\b|ohook|office.?activat'
function Get-ActivatorTasks {
  if ($fake) { return @() }
  try {
    Get-ScheduledTask -ErrorAction Stop | Where-Object {
      $acts = ($_.Actions | ForEach-Object { "$($_.Execute) $($_.Arguments)" }) -join ' '
      "$($_.TaskPath)$($_.TaskName) $acts" -match $ActivatorPattern
    } | ForEach-Object { [pscustomobject]@{ Path = $_.TaskPath; Name = $_.TaskName; Runs = (($_.Actions | ForEach-Object { "$($_.Execute) $($_.Arguments)".Trim() }) -join '; ') } }
  } catch { @() }
}

# ---------------------------------------------------------------- force clean-up plan
$OfficeProcs = 'WINWORD', 'EXCEL', 'POWERPNT', 'MSACCESS', 'OUTLOOK', 'ONENOTE', 'ONENOTEM', 'MSPUB', 'lync', 'GROOVE', 'VISIO', 'WINPROJ', 'MSOSYNC', 'MSOUC', 'msoia', 'msoasb',
               'OfficeClickToRun', 'OfficeC2RClient', 'IntegratedOffice', 'integrator', 'AppVShNotify', 'FIRSTRUN', 'setlang'
function Get-ProgramDirs { @($env:ProgramFiles, ${env:ProgramFiles(x86)}) | Where-Object { $_ } | Select-Object -Unique }
function Get-CommonDirs { @($env:CommonProgramFiles, ${env:CommonProgramFiles(x86)}) | Where-Object { $_ } | Select-Object -Unique }

function Get-ForcePlan([bool]$msiStays) {
  $plan = New-Object System.Collections.Generic.List[object]
  function Add($kind, $target, $label) { $plan.Add([pscustomobject]@{ Kind = $kind; Target = $target; Label = $label }) }
  if (-not $fake) {
    foreach ($p in @(Get-Process -Name $OfficeProcs -ErrorAction SilentlyContinue)) { Add 'Process' $p.Id "Close $($p.ProcessName).exe (process $($p.Id))" }
    if (Get-Service ClickToRunSvc -ErrorAction SilentlyContinue) { Add 'Service' 'ClickToRunSvc' 'Stop and delete the Office ClickToRun service' }
    try { foreach ($t in @(Get-ScheduledTask -TaskPath '\Microsoft\Office\' -ErrorAction Stop)) { Add 'Task' "$($t.TaskPath)|$($t.TaskName)" "Scheduled task  $($t.TaskPath)$($t.TaskName)" } } catch { }
  }
  foreach ($pf in Get-ProgramDirs) {
    # the whole "Microsoft Office" folder only when no MSI Office stays behind (MSI Office lives there too)
    $subs = if ($msiStays) { 'Microsoft Office\root', 'Microsoft Office\Updates', 'Microsoft Office\PackageManifests', 'Microsoft Office\PackageSunrisePolicies' } else { 'Microsoft Office', 'Microsoft Office 15', 'Microsoft Office 16' }
    foreach ($s in $subs) { $d = Get-FsPath (Join-Path $pf $s); if (Test-Path -LiteralPath $d) { Add 'Folder' $d "Folder  $d" } }
  }
  foreach ($cf in Get-CommonDirs) { $d = Get-FsPath (Join-Path $cf 'Microsoft Shared\ClickToRun'); if (Test-Path -LiteralPath $d) { Add 'Folder' $d "Folder  $d" } }
  foreach ($s in 'Microsoft\ClickToRun', 'Microsoft\Office\ClickToRunPackageLocker') { $d = Get-FsPath (Join-Path $env:ProgramData $s); if (Test-Path -LiteralPath $d) { Add 'Folder' $d "Folder  $d" } }
  foreach ($k in 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\ClickToRun', 'HKLM:\SOFTWARE\Microsoft\AppVISV',
                 'HKLM:\SOFTWARE\Microsoft\Office\15.0\ClickToRun', 'HKLM:\SOFTWARE\Microsoft\Office\16.0\ClickToRunStore') {
    $k2 = Get-RegPath $k; if (Test-Path $k2) { Add 'RegKey' $k2 "Registry  $k" }
  }
  foreach ($u in @(Get-C2RUninstallKeys)) { $n = (Get-ItemProperty $u).DisplayName; if (-not $n) { $n = Split-Path $u -Leaf }; Add 'RegKey' $u "Uninstall entry  $n" }
  # shortcuts that point into Click-to-Run Office
  $lnkDirs = @((Get-FsPath (Join-Path $env:ProgramData 'Microsoft\Windows\Start Menu\Programs')), (Get-FsPath (Join-Path $env:PUBLIC 'Desktop')))
  $sh = $null; if (-not $fake) { try { $sh = New-Object -ComObject WScript.Shell } catch { } }
  foreach ($dir in $lnkDirs) {
    if (-not (Test-Path -LiteralPath $dir)) { continue }
    foreach ($l in @(Get-ChildItem -LiteralPath $dir -Filter *.lnk -Recurse -Depth 1 -ErrorAction SilentlyContinue)) {
      $hit = $false
      if ($fake) { $hit = $l.BaseName -match '^(Word|Excel|PowerPoint|Access|Outlook( \(classic\))?|OneNote|Publisher|Skype for Business)( 20\d\d)?$' }
      elseif ($sh) { try { $hit = $sh.CreateShortcut($l.FullName).TargetPath -match '\\Microsoft Office\\(root\\)?Office1[56]\\|\\ClickToRun\\' } catch { } }
      if ($hit) { Add 'File' $l.FullName "Shortcut  $($l.FullName)" }
    }
  }
  $plan
}

function Get-LicencePlan {
  $plan = New-Object System.Collections.Generic.List[object]
  function Add($kind, $target, $label) { $plan.Add([pscustomobject]@{ Kind = $kind; Target = $target; Label = $label }) }
  foreach ($l in @(Get-OfficeLicences)) { Add 'Licence' $l "Product key  $($l.Name)  (key ends $($l.Key))" }
  foreach ($k in 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\SoftwareProtectionPlatform\' + $OfficeAppId) {
    $k2 = Get-RegPath $k; if (Test-Path $k2) { Add 'RegKey' $k2 "Office KMS settings  $k" }
  }
  foreach ($k in 'HKLM:\SOFTWARE\Microsoft\OfficeSoftwareProtectionPlatform', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\OfficeSoftwareProtectionPlatform') {
    $k2 = Get-RegPath $k
    if (Test-Path $k2) { $p = Get-ItemProperty $k2; foreach ($v in 'KeyManagementServiceName', 'KeyManagementServicePort') { if ($null -ne $p.$v) { Add 'RegValue' "$k2|$v" "KMS setting  $v = $($p.$v)" } } }
  }
  # per-user licence tokens (Microsoft 365 sign-in licences), every profile on this PC
  $usersRoot = Get-FsPath 'C:\Users'
  foreach ($u in @(Get-ChildItem -LiteralPath $usersRoot -Directory -ErrorAction SilentlyContinue)) {
    $d = Join-Path $u.FullName 'AppData\Local\Microsoft\Office\Licenses'
    if (Test-Path -LiteralPath $d) { Add 'Folder' $d "Licence tokens  $d" }
  }
  $hives = if ($fake) { @(Get-RegPath 'HKU:\S-1-5-21-TEST') } else { @(Get-ChildItem 'Registry::HKEY_USERS' -ErrorAction SilentlyContinue | Where-Object { $_.PSChildName -match '^S-1-5-21-[\d-]+$' } | ForEach-Object { $_.PSPath }) }
  foreach ($h in $hives) { foreach ($s in 'Software\Microsoft\Office\16.0\Common\Licensing', 'Software\Microsoft\Office\15.0\Common\Licensing') { $k = Join-Path $h $s; if (Test-Path $k) { Add 'RegKey' $k "Signed-in licence  $($k -replace '^.*HKEY_USERS\\', 'HKU\')" } } }
  $plan
}

# ---------------------------------------------------------------- doing it
function Remove-PlanItem($it) {
  if ($fake -and $it.Kind -in 'Process', 'Service', 'Task', 'Licence') { Log 'info' "test - skipped: $($it.Label)"; return }
  try {
    switch ($it.Kind) {
      'Process' { Stop-Process -Id $it.Target -Force -ErrorAction Stop }
      'Service' { Stop-Service ClickToRunSvc -Force -ErrorAction SilentlyContinue; $o = & sc.exe delete ClickToRunSvc 2>&1; if ($LASTEXITCODE -notin 0, 1072) { throw "sc delete: $o" }; if ($LASTEXITCODE -eq 1072) { $script:NeedRestart = $true } }
      'Task' { $p, $n = $it.Target -split '\|', 2; Unregister-ScheduledTask -TaskPath $p -TaskName $n -Confirm:$false -ErrorAction Stop }
      'Folder' { Remove-Item -LiteralPath $it.Target -Recurse -Force -ErrorAction Stop }
      'File' { Remove-Item -LiteralPath $it.Target -Force -ErrorAction Stop }
      'RegKey' { Remove-Item -LiteralPath $it.Target -Recurse -Force -ErrorAction Stop }
      'RegValue' { $k, $v = $it.Target -split '\|', 2; Remove-ItemProperty -LiteralPath $k -Name $v -Force -ErrorAction Stop }
      'Licence' { $null = Invoke-CimMethod -InputObject $it.Target.Obj -MethodName UninstallProductKey -ErrorAction Stop }
    }
    $script:Removed++; Log 'ok' "Removed: $($it.Label)"
  } catch {
    $script:Failed++
    if ($it.Kind -eq 'Folder') { $script:NeedRestart = $true; Log 'warn' "Not fully removed (files in use): $($it.Target)" }
    else { Log 'warn' "Could not remove: $($it.Label) - $($_.Exception.Message)" }
  }
}

# ---------------------------------------------------------------- report what is here
$c2r = Get-C2R
$msiList = @(Get-MsiOffice)
Emit 'INFO' 'c2r' $(if ($c2r) { "$($c2r.Products)  $($c2r.Version)  ($($c2r.Platform))" } else { '' })
foreach ($m in $msiList) { Emit 'INFO' 'msi' "$($m.Name)  $($m.Version)" }
$lic = if ($Licenses -or $Mode -eq 'Preview') { @(Get-OfficeLicences) } else { @() }
foreach ($l in $lic) { Emit 'INFO' 'licence' "$($l.Name)  (key ends $($l.Key))$(if ($l.Kms) { "  KMS: $($l.Kms)" })" }
$acts = @(Get-ActivatorTasks)
foreach ($a in $acts) { Emit 'INFO' 'activator' "$($a.Path)$($a.Name)  ->  $($a.Runs)" }

$msiStays = ([bool]$msiList -and -not $Msi)      # MSI Office present and not being removed
$forcePlan = if ($Force) { @(Get-ForcePlan $msiStays) } else { @() }
$licPlan = if ($Licenses) { @(Get-LicencePlan) } else { @() }

if (-not $run) {
  if ($Normal) { Emit 'ITEM' 'normal' $(if ($c2r) { "Microsoft's setup uninstalls  $($c2r.Products)" } else { 'Nothing - no Click-to-Run Office found' }) }
  if ($Msi) { if ($msiList) { foreach ($m in $msiList) { Emit 'ITEM' 'msi' "msiexec /x  $($m.Name)" } } else { Emit 'ITEM' 'msi' 'Nothing - no MSI Office found' } }
  if ($Force) { if ($forcePlan) { foreach ($i in $forcePlan) { Emit 'ITEM' 'force' $i.Label } } else { Emit 'ITEM' 'force' 'Nothing left to clean' } }
  if ($Licenses) { if ($licPlan) { foreach ($i in $licPlan) { Emit 'ITEM' 'licence' $i.Label } } else { Emit 'ITEM' 'licence' 'No Office licences found' } }
  if ($Activators) { if ($acts) { foreach ($a in $acts) { Emit 'ITEM' 'activator' "Scheduled task  $($a.Path)$($a.Name)" } } else { Emit 'ITEM' 'activator' 'No activator tasks found' } }
  Emit 'DONE' 'preview' ''
  return
}

# ---------------------------------------------------------------- run
if ($Normal -and $c2r) {
  if ($fake) { Log 'info' "test - skipped: setup.exe /configure (Remove All)" }
  elseif (-not (Test-Path $OdtExe)) { Log 'error' "setup.exe not found - normal uninstall skipped." }
  else {
    foreach ($p in @(Get-Process -Name $OfficeProcs[0..13] -ErrorAction SilentlyContinue)) { try { Stop-Process -Id $p.Id -Force -ErrorAction Stop; Log 'info' "Closed $($p.ProcessName)." } catch { } }
    $xmlPath = Join-Path $WorkDir 'remove.xml'
    $logDir = Join-Path $WorkDir 'logs'; New-Item -ItemType Directory -Force $logDir | Out-Null
    @"
<Configuration>
  <Remove All="TRUE" />
  <Display Level="None" AcceptEULA="TRUE" />
  <Property Name="FORCEAPPSHUTDOWN" Value="TRUE" />
  <Logging Level="Standard" Path="$([Security.SecurityElement]::Escape($logDir))" />
</Configuration>
"@ | Out-File $xmlPath -Encoding utf8
    Log 'info' "Microsoft's setup is uninstalling $($c2r.Products) - this takes a few minutes."
    $p = Start-Process -FilePath $OdtExe -ArgumentList "/configure `"$xmlPath`"" -WorkingDirectory (Split-Path $OdtExe) -WindowStyle Hidden -PassThru -Wait
    if ($p.ExitCode -eq 0) { Log 'ok' 'Microsoft''s setup finished the uninstall.' } else { Log 'warn' "Microsoft's setup ended with code $($p.ExitCode) - the force clean-up will remove what is left." }
  }
}
if ($Msi -and $msiList) {
  foreach ($m in $msiList) {
    if ($fake) { Log 'info' "test - skipped: msiexec /x $($m.Code)  ($($m.Name))"; continue }
    Log 'info' "Uninstalling $($m.Name) ..."
    $p = Start-Process msiexec.exe -ArgumentList "/x $($m.Code) /qn /norestart" -PassThru -Wait
    switch ($p.ExitCode) { 0 { Log 'ok' "Removed $($m.Name)." } 1605 { Log 'info' "$($m.Name) was already gone." } 3010 { $script:NeedRestart = $true; Log 'ok' "Removed $($m.Name) (restart needed)." } default { $script:Failed++; Log 'warn' "$($m.Name): msiexec ended with code $($p.ExitCode)." } }
  }
}
if ($Force) {
  Log 'info' 'Force clean-up of what is left ...'
  $plan = @(Get-ForcePlan $msiStays)      # read again: the normal uninstall changed things
  $order = @{ Process = 0; Service = 1; Task = 2; File = 3; Folder = 4; RegKey = 5 }
  foreach ($i in ($plan | Sort-Object { $order[$_.Kind] })) { Remove-PlanItem $i }
  if (-not $plan) { Log 'ok' 'Nothing was left to clean.' }
}
if ($Licenses) {
  Log 'info' 'Removing Office licences ...'
  foreach ($i in @(Get-LicencePlan)) { Remove-PlanItem $i }
}
if ($Activators) {
  foreach ($a in $acts) { Remove-PlanItem ([pscustomobject]@{ Kind = 'Task'; Target = "$($a.Path)|$($a.Name)"; Label = "Activator task  $($a.Path)$($a.Name)" }) }
}
Emit 'DONE' 'run' "removed=$script:Removed failed=$script:Failed restart=$script:NeedRestart"
