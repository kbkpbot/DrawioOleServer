$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$out = Join-Path $root 'out'
$target = Join-Path $out 'insert.pptx'
Remove-Item $target -ErrorAction SilentlyContinue
. (Join-Path $PSScriptRoot '_test-run.ps1')
$ppt = New-PowerPointApplication
try {
  $pres = $ppt.Presentations.Add(-1)
  $slide = $pres.Slides.Add(1, 1)
  $shape = $slide.Shapes.AddOLEObject(80, 80, 600, 360, 'DrawioOle.Document', '', 0, 0)
  Write-Host "Added $($shape.Name) ProgID=$($shape.OLEFormat.ProgID)"
  $pres.SaveAs($target, 24)
  $pres.Close()
} finally { $ppt.Quit() }
Add-Type -AssemblyName System.IO.Compression.FileSystem
$z = [IO.Compression.ZipFile]::OpenRead($target)
$entries = $z.Entries | ForEach-Object { $_.FullName }
$z.Dispose()
$bin = $entries | Where-Object { $_ -like 'ppt/embeddings/oleObject*.bin' } | Select-Object -First 1
$emf = $entries | Where-Object { $_ -like 'ppt/media/image*.emf' } | Select-Object -First 1
if (-not $bin) { throw 'Missing OLE binary in pptx' }
if (-not $emf) { throw 'Missing EMF preview in pptx' }
Write-Host "OK $bin $emf"
