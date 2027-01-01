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
$out = Join-Path $root 'out'
$target = Join-Path $out 'edited.pptx'
Invoke-SafeRemove @($target)
$log = Join-Path (Join-Path $env:LOCALAPPDATA 'DrawioOleServer') 'drawio-ole-server.log'
$logStart = if (Test-Path $log) { (Get-Item $log).Length } else { 0 }

. (Join-Path $PSScriptRoot '_test-run.ps1')
$ppt = New-PowerPointApplication
$serverPids = @()
try {
  $pres = $ppt.Presentations.Add(-1)
  $slide = $pres.Slides.Add(1, 1)
  $shape = $slide.Shapes.AddOLEObject(80, 80, 600, 360, 'DrawioOle.Document', '', 0, 0)
  Start-Sleep -Seconds 2
  Write-Host 'Activating OLE object...'
  $shape.OLEFormat.Activate()
  Start-Sleep -Seconds 8
  $serverPids = @(Get-CimInstance Win32_Process -Filter "Name='DrawioOleServer.exe'" | ForEach-Object { "[$($_.ProcessId):" })
  $pres.SaveAs($target, 24)
  try { $pres.Close() } catch { }
} finally { $ppt.Quit() }

Add-Type -AssemblyName System.IO.Compression.FileSystem
$z = [IO.Compression.ZipFile]::OpenRead($target)
$entries = $z.Entries | ForEach-Object { $_.FullName }
$z.Dispose()
if (-not ($entries -like 'ppt/embeddings/oleObject*.bin')) { throw 'Missing OLE binary' }
if (-not ($entries -like 'ppt/media/image*.emf')) { throw 'Missing EMF preview' }
if (-not (Test-Path $log)) { throw 'Server log missing' }
if ((Get-Item $log).Length -le $logStart) { throw 'No new server log entries for this run' }
$fs = [IO.File]::Open($log, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
try {
  $fs.Position = $logStart
  $content = (New-Object IO.StreamReader($fs)).ReadToEnd()
} finally { $fs.Dispose() }
if ($content -notmatch 'Editor window opened' -or $content -notmatch 'event":"init"') {
  throw 'Independent editor window / embed handshake not observed'
}
if ($serverPids.Count -gt 0) {
  $matched = @($serverPids | Where-Object { $content.Contains($_) })
  if ($matched.Count -eq 0) { throw 'Server log does not contain a live server pid from this run' }
}
Write-Host 'OK editor activation, embed handshake and pptx preview'
