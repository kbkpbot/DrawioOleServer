$ErrorActionPreference = 'Stop'
function Invoke-SafeRemove([string[]]$paths, [switch]$Recurse) {
  foreach ($path in $paths) {
    if (Test-Path $path) {
      if ($Recurse) { Remove-Item $path -Recurse -Force -ErrorAction SilentlyContinue }
      else { Remove-Item $path -Force -ErrorAction SilentlyContinue }
    }
  }
}
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$child = Join-Path $env:TEMP 'drawio-ole-offline-child.ps1'
$childOut = Join-Path $env:TEMP 'drawio-ole-offline-child.out.log'
$childErr = Join-Path $env:TEMP 'drawio-ole-offline-child.err.log'
$netlog = Join-Path $env:TEMP 'drawio-ole-netlog.json'
$log = Join-Path (Join-Path $env:LOCALAPPDATA 'DrawioOleServer') 'drawio-ole-server.log'
$logStart = if (Test-Path $log) { (Get-Item $log).Length } else { 0 }
Invoke-SafeRemove @($netlog, $childOut, $childErr)

# WebView2's CoreWebView2Environment is cached per server process: a DrawioOleServer.exe
# left running by an earlier test ignores DRAWIO_OLE_NETLOG, so no net-log is written and
# a stale COM host (PowerPoint /Automation -Embedding) would attach to it instead.
Get-CimInstance Win32_Process -Filter "Name='DrawioOleServer.exe' OR Name='POWERPNT.EXE'" |
  Where-Object { $_.CommandLine -match '-Embedding' } |
  ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
Start-Sleep -Milliseconds 500

# Drives a full insert + activation + save-refresh cycle in a child process while
# the parent samples TCP connections owned by our WebView2 profile processes.
@'
param([string]$Root)
$ErrorActionPreference = 'Stop'
function Invoke-SafeRemove([string[]]$paths, [switch]$Recurse) {
  foreach ($path in $paths) {
    if (Test-Path $path) {
      if ($Recurse) { Remove-Item $path -Recurse -Force -ErrorAction SilentlyContinue }
      else { Remove-Item $path -Force -ErrorAction SilentlyContinue }
    }
  }
}
$out = Join-Path $Root 'out'
$target = Join-Path $out 'offline-traffic.pptx'
Invoke-SafeRemove @($target)
$fixture = Join-Path $Root 'fixtures\sample.drawio'
if (Test-Path $fixture) {
  $sample = Get-Item $fixture
} else {
  $sample = Get-ChildItem (Join-Path $Root '*.drawio') -ErrorAction SilentlyContinue |
    Where-Object { $_.BaseName -notmatch '\.' } | Select-Object -First 1
  if (-not $sample) { $sample = Get-ChildItem (Join-Path $Root '*.drawio') | Select-Object -First 1 }
}
$ppt = $null
for ($i = 0; $i -lt 5 -and -not $ppt; $i++) {
  try { $ppt = New-Object -ComObject PowerPoint.Application } catch { Start-Sleep -Seconds 2 }
}
if (-not $ppt) { throw 'PowerPoint COM unavailable' }
try {
  $pres = $ppt.Presentations.Add(-1)
  $slide = $pres.Slides.Add(1, 1)
  if ($sample) {
    $shape = $slide.Shapes.AddOLEObject(80, 80, 600, 360, '', $sample.FullName, 0, 0)
  } else {
    $shape = $slide.Shapes.AddOLEObject(80, 80, 600, 360, 'DrawioOle.Document', '', 0, 0)
  }
  Start-Sleep -Seconds 2
  $shape.OLEFormat.Activate()
  Start-Sleep -Seconds 6
  $pres.SaveAs($target, 24)
  Start-Sleep -Seconds 2
  try { $pres.Close() } catch { }
} finally { $ppt.Quit() }
Write-Host 'CHILD OK'
'@ | Set-Content -Path $child -Encoding ASCII

function Get-OurPids {
  $pids = @()
  Get-CimInstance Win32_Process -Filter "Name='msedgewebview2.exe' OR Name='DrawioOleServer.exe'" |
    ForEach-Object {
      $cl = [string]$_.CommandLine
      if ($cl -like '*drawio-ole-server-wv2-*' -or $_.Name -eq 'DrawioOleServer.exe') {
        $pids += [int]$_.ProcessId
      }
    }
  return @($pids | Select-Object -Unique)
}

function Get-ExternalConnections([int[]]$pids) {
  $found = @()
  foreach ($procId in $pids) {
    try {
      Get-NetTCPConnection -OwningProcess $procId -ErrorAction SilentlyContinue |
        Where-Object {
          $r = $_.RemoteAddress
          $_.RemotePort -gt 0 -and $r -ne '0.0.0.0' -and $r -ne '::' -and
          $r -notlike '127.*' -and $r -ne '::1'
        } | ForEach-Object {
          $found += "pid=$procId $($_.LocalAddress):$($_.LocalPort) -> $($_.RemoteAddress):$($_.RemotePort) state=$($_.State)"
        }
    } catch { }
  }
  return @($found | Select-Object -Unique)
}

# Chromium net-log is enabled only for this diagnostic run via DRAWIO_OLE_DIAG=1.
$env:DRAWIO_OLE_DIAG = '1'
$env:DRAWIO_OLE_NETLOG = $netlog

$childProc = Start-Process -FilePath 'powershell.exe' `
  -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', "`"$child`"", '-Root', "`"$root`"") `
  -PassThru -WindowStyle Hidden -RedirectStandardOutput $childOut -RedirectStandardError $childErr

$allExternal = New-Object System.Collections.Generic.HashSet[string]
$seenPids = New-Object System.Collections.Generic.HashSet[int]
$samples = 0
try {
  while (-not $childProc.HasExited -or $samples -lt 4) {
    $pids = Get-OurPids
    foreach ($p in $pids) { [void]$seenPids.Add($p) }
    foreach ($c in (Get-ExternalConnections $pids)) { [void]$allExternal.Add($c) }
    $samples++
    Start-Sleep -Milliseconds 300
    if ($samples -gt 400) { throw 'Offline traffic monitor timed out' }
  }
  if (-not $childProc.HasExited) { $childProc.WaitForExit(10000) | Out-Null }
  $childProc.Refresh()
  $exitCode = $childProc.ExitCode
  if ($null -eq $exitCode) { $exitCode = 0 }
  if ($exitCode -ne 0) {
    Write-Host '--- CHILD STDOUT ---'
    if (Test-Path $childOut) { Get-Content $childOut }
    Write-Host '--- CHILD STDERR ---'
    if (Test-Path $childErr) { Get-Content $childErr }
    throw "Child automation failed (exit $exitCode)"
  }
} finally {
  if (-not $childProc.HasExited) { Stop-Process -Id $childProc.Id -Force -ErrorAction SilentlyContinue }
  Invoke-SafeRemove @($child, $childOut, $childErr)
}

$blocked = @()
if (Test-Path $log) {
  $fs = [IO.File]::Open($log, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
  try {
    $fs.Position = [Math]::Min($logStart, $fs.Length)
    $content = (New-Object IO.StreamReader($fs)).ReadToEnd()
  } finally { $fs.Dispose() }
  $blocked = @($content -split "`r?`n" | Where-Object { $_ -like '*BLOCKED external request:*' })
}

# Chromium net-log distinguishes webapp content requests from Edge WebView2 runtime's own
# background config/SmartScreen connections (which any WebView2 host makes on startup).
$urls = @()
if (Test-Path $netlog) {
  Get-Content $netlog | ForEach-Object {
    if ($_ -match '"url"\s*:\s*"([^"]+)"') { $urls += $Matches[1] }
  }
}
$localPrefixes = @('http://drawio.ole.local/', 'https://drawio.ole.local/', 'data:', 'blob:', 'about:', 'edge://', 'chrome://', 'devtools://')
$edgeInfraHosts = @('config.edge.skype.com', 'nav-edge.smartscreen.microsoft.com',
    'data-edge.smartscreen.microsoft.com', 'telem-edge.smartscreen.microsoft.com')
$externalUrls = @($urls | Where-Object {
  $u = $_
  $isLocal = $false
  foreach ($p in $localPrefixes) { if ($u.StartsWith($p)) { $isLocal = $true; break } }
  if ($isLocal) { return $false }
  try {
    $reqHost = ([Uri]$u).Host
    foreach ($h in $edgeInfraHosts) { if ($reqHost -eq $h) { return $false } }
  } catch { }
  return $true
} | Select-Object -Unique)

Write-Host "Monitored $samples samples across $($seenPids.Count) owned processes"
Write-Host "Observed external TCP connections (Edge runtime infra): $($allExternal.Count)"
foreach ($c in $allExternal) { Write-Host "  $c" }
Write-Host "Blocked external requests (handled with 403): $($blocked.Count)"
foreach ($b in $blocked) { Write-Host "  $b" }
if (-not (Test-Path $netlog) -or $urls.Count -eq 0) {
  throw 'Chromium net-log not captured; ensure no stale Office host is running before this check'
}
Write-Host "Netlog URL entries: $($urls.Count); non-local content URLs: $($externalUrls.Count)"
foreach ($u in $externalUrls) { Write-Host "  CONTENT: $u" }
if ($externalUrls.Count -gt 0) {
  throw 'External webapp content request detected in Chromium netlog'
}
if ($blocked.Count -gt 0) {
  throw 'External request reached WebResourceRequested filter (offline boundary too permissive)'
}
Write-Host 'OFFLINE TRAFFIC OK: zero external webapp content requests'
