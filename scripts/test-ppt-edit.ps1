$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$out = Join-Path $root 'out'
$target = Join-Path $out 'edited.pptx'
Remove-Item $target -ErrorAction SilentlyContinue
$env:DRAWIO_OLE_TEST_AUTOSAVE = '1'

$ppt = New-Object -ComObject PowerPoint.Application
try {
  $pres = $ppt.Presentations.Add(-1)
  $slide = $pres.Slides.Add(1, 1)
  $shape = $slide.Shapes.AddOLEObject(80, 80, 600, 360, 'DrawioOle.Document', '', 0, 0)
  Start-Sleep -Seconds 2
  Write-Host 'Activating OLE object...'
  $shape.OLEFormat.Activate()
  Start-Sleep -Seconds 10
  $pres.SaveAs($target, 24)
  $pres.Close()
} finally { $ppt.Quit() }
Remove-Item Env:DRAWIO_OLE_TEST_AUTOSAVE -ErrorAction SilentlyContinue

Add-Type -AssemblyName System.IO.Compression.FileSystem
function Get-Emf($path) {
  $z = [IO.Compression.ZipFile]::OpenRead($path)
  $e = $z.Entries | Where-Object { $_.FullName -like 'ppt/media/image*.emf' } | Select-Object -First 1
  if (-not $e) { $z.Dispose(); return $null }
  $ms = New-Object System.IO.MemoryStream
  $s = $e.Open(); $s.CopyTo($ms); $s.Close(); $z.Dispose()
  return $ms.ToArray()
}
$before = Get-Emf (Join-Path $out 'insert.pptx')
$after = Get-Emf $target
if (-not $after) { throw 'No EMF in edited.pptx' }
if ($before -and $after.Length -eq $before.Length -and ([Convert]::ToBase64String($before) -eq [Convert]::ToBase64String($after))) {
  throw 'EMF preview was not updated after editor save'
}
[IO.File]::WriteAllBytes((Join-Path $out 'edited-preview.emf'), $after)
Write-Host "OK edited.pptx EMF=$($after.Length) bytes (was $($before.Length))"
