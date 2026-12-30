$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$target = Join-Path $root 'out\edited.pptx'
if (-not (Test-Path $target)) { throw 'edited.pptx missing; run test-ppt-edit.ps1 first' }
Add-Type -AssemblyName System.IO.Compression.FileSystem
$z = [IO.Compression.ZipFile]::OpenRead($target)
$hasBin = ($z.Entries | Where-Object { $_.FullName -like 'ppt/embeddings/oleObject*.bin' }).Count -gt 0
$hasEmf = ($z.Entries | Where-Object { $_.FullName -like 'ppt/media/image*.emf' }).Count -gt 0
$z.Dispose()
if (-not ($hasBin -and $hasEmf)) { throw 'OLE binary or EMF preview missing' }
$ppt = $null
for ($i = 0; $i -lt 5 -and -not $ppt; $i++) {
  try { $ppt = New-Object -ComObject PowerPoint.Application }
  catch { Start-Sleep -Seconds 2 }
}
if (-not $ppt) { throw 'PowerPoint COM unavailable' }
try {
  $pres = $ppt.Presentations.Open($target, -1, 0, 0)
  $shapes = $pres.Slides.Item(1).Shapes
  $ole = $null
  foreach ($s in $shapes) { if ($s.Type -eq 7) { $ole = $s; break } }
  if (-not $ole) { throw 'No embedded OLE shape found' }
  Write-Host "OK no-server view: OLE shape=$($ole.Name) ProgID=$($ole.OLEFormat.ProgID), OLE bin=$hasBin, EMF=$hasEmf"
  $pres.Close()
} finally { $ppt.Quit() }
