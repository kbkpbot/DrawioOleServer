$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$out = Join-Path $root 'out'
$target = Join-Path $out 'edited.pptx'
Remove-Item $target -ErrorAction SilentlyContinue

$ppt = New-Object -ComObject PowerPoint.Application
try {
  $pres = $ppt.Presentations.Add(-1)
  $slide = $pres.Slides.Add(1, 1)
  $shape = $slide.Shapes.AddOLEObject(80, 80, 600, 360, 'DrawioOle.Document', '', 0, 0)
  Start-Sleep -Seconds 2
  Write-Host 'Activating OLE object...'
  $shape.OLEFormat.Activate()
  Start-Sleep -Seconds 8
  $pres.SaveAs($target, 24)
  $pres.Close()
} finally { $ppt.Quit() }

Add-Type -AssemblyName System.IO.Compression.FileSystem
$z = [IO.Compression.ZipFile]::OpenRead($target)
$entries = $z.Entries | ForEach-Object { $_.FullName }
$z.Dispose()
if (-not ($entries -like 'ppt/embeddings/oleObject*.bin')) { throw 'Missing OLE binary' }
if (-not ($entries -like 'ppt/media/image*.emf')) { throw 'Missing EMF preview' }
$log = Join-Path $env:LOCALAPPDATA 'Temp\opencode\drawio-ole-server.log'
if (-not (Test-Path $log)) { throw 'Server log missing' }
$content = Get-Content $log -Raw
if ($content -notmatch 'Editor window opened' -or $content -notmatch 'event":"init"') {
  throw 'Independent editor window / embed handshake not observed'
}
Write-Host 'OK editor activation, embed handshake and pptx preview'
