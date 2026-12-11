<#
  Builds "Office Custom Installer.exe" from office-installer.ps1 + office-remove.ps1 + native.cs in the parent folder.
  Needs nothing extra: uses the C# compiler that comes with Windows (.NET Framework 4.x).
    powershell -ExecutionPolicy Bypass -File build\build.ps1
  -TestBuild: "Office Custom Installer (test).exe" that does not ask for admin rights (testing with -NoInstall).
#>
param([switch]$TestBuild)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$here = $PSScriptRoot; $root = Split-Path $here
$csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
if (-not (Test-Path $csc)) { $csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe' }
if (-not (Test-Path $csc)) { throw '.NET Framework 4 C# compiler (csc.exe) not found.' }

# Microsoft's Office Deployment Tool is NOT packed: the program downloads it from Microsoft on first use.

# ---- icon: blue rounded square, white app window with a download arrow badge (own design) ----
$ico = Join-Path $here 'app.ico'
$pngs = foreach ($s in 256, 48, 32, 16) {
  $bmp = New-Object Drawing.Bitmap($s, $s); $g = [Drawing.Graphics]::FromImage($bmp)
  $g.SmoothingMode = 'AntiAlias'; $g.Clear([Drawing.Color]::Transparent)
  $k = $s / 256.0
  function RR($x, $y, $w, $h, $r) {
    $p = New-Object Drawing.Drawing2D.GraphicsPath; $d = [float](2 * $r)
    $p.AddArc($x, $y, $d, $d, 180, 90); $p.AddArc($x + $w - $d, $y, $d, $d, 270, 90)
    $p.AddArc($x + $w - $d, $y + $h - $d, $d, $d, 0, 90); $p.AddArc($x, $y + $h - $d, $d, $d, 90, 90); $p.CloseFigure(); $p
  }
  $g.FillPath((New-Object Drawing.SolidBrush([Drawing.Color]::FromArgb(15, 108, 189))), (RR (8 * $k) (8 * $k) (240 * $k) (240 * $k) (32 * $k)))
  # app window
  $g.FillPath([Drawing.Brushes]::White, (RR (40 * $k) (48 * $k) (150 * $k) (150 * $k) (14 * $k)))
  $g.FillRectangle((New-Object Drawing.SolidBrush([Drawing.Color]::FromArgb(207, 225, 243))), (40 * $k), (76 * $k), (150 * $k), (6 * $k))
  if ($s -ge 32) {
    $pen = New-Object Drawing.Pen([Drawing.Color]::FromArgb(15, 108, 189), [Math]::Max(2, 10 * $k)); $pen.StartCap = 'Round'; $pen.EndCap = 'Round'
    $g.DrawLine($pen, (62 * $k), (106 * $k), (150 * $k), (106 * $k)); $g.DrawLine($pen, (62 * $k), (132 * $k), (128 * $k), (132 * $k)); $g.DrawLine($pen, (62 * $k), (158 * $k), (110 * $k), (158 * $k))
  }
  # download badge
  $g.FillEllipse((New-Object Drawing.SolidBrush([Drawing.Color]::FromArgb(30, 123, 52))), (142 * $k), (142 * $k), (92 * $k), (92 * $k))
  $g.DrawEllipse((New-Object Drawing.Pen([Drawing.Color]::White, [Math]::Max(1, 6 * $k))), (142 * $k), (142 * $k), (92 * $k), (92 * $k))
  $ap = New-Object Drawing.Pen([Drawing.Color]::White, [Math]::Max(2, 11 * $k)); $ap.StartCap = 'Round'; $ap.EndCap = 'Round'; $ap.LineJoin = 'Round'
  $g.DrawLine($ap, (188 * $k), (162 * $k), (188 * $k), (212 * $k))
  $g.DrawLines($ap, [Drawing.PointF[]]@((New-Object Drawing.PointF((168 * $k), (194 * $k))), (New-Object Drawing.PointF((188 * $k), (214 * $k))), (New-Object Drawing.PointF((208 * $k), (194 * $k)))))
  $g.Dispose()
  $ms = New-Object IO.MemoryStream; $bmp.Save($ms, [Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
  [pscustomobject]@{ Size = $s; Bytes = $ms.ToArray() }
}
$fs = [IO.File]::Create($ico); $bw = New-Object IO.BinaryWriter($fs)
$bw.Write([uint16]0); $bw.Write([uint16]1); $bw.Write([uint16]$pngs.Count)
$off = 6 + 16 * $pngs.Count
foreach ($p in $pngs) {
  $b = if ($p.Size -ge 256) { 0 } else { $p.Size }
  $bw.Write([byte]$b); $bw.Write([byte]$b); $bw.Write([byte]0); $bw.Write([byte]0)
  $bw.Write([uint16]1); $bw.Write([uint16]32); $bw.Write([uint32]$p.Bytes.Length); $bw.Write([uint32]$off); $off += $p.Bytes.Length
}
foreach ($p in $pngs) { $bw.Write($p.Bytes) }
$bw.Close()
Copy-Item $ico (Join-Path $root 'app.ico') -Force

$man = Join-Path $here 'admin.manifest'
if ($TestBuild) {
  $man = Join-Path $here 'test.manifest'
  (Get-Content (Join-Path $here 'admin.manifest') -Raw).Replace('requireAdministrator', 'asInvoker') | Set-Content $man -Encoding utf8
}
$out = Join-Path $root $(if ($TestBuild) { 'Office Custom Installer (test).exe' } else { 'Office Custom Installer.exe' })
$res = 'office-installer.ps1', 'office-remove.ps1', 'app.ico' | ForEach-Object { "/resource:$(Join-Path $root $_),$_" }
$sma = (Get-ChildItem (Join-Path $env:WINDIR 'Microsoft.NET\assembly\GAC_MSIL\System.Management.Automation') -Recurse -Filter System.Management.Automation.dll | Select-Object -First 1).FullName
& $csc /nologo /target:winexe /platform:anycpu /optimize+ "/out:$out" "/win32icon:$ico" "/win32manifest:$man" `
  /reference:System.Windows.Forms.dll "/reference:$sma" $res (Join-Path $here 'Launcher.cs') (Join-Path $root 'native.cs')
if ($LASTEXITCODE -ne 0) { throw "csc failed ($LASTEXITCODE)" }
if ($TestBuild) { Remove-Item $man }
Get-Item $out | Select-Object Name, Length, LastWriteTime
