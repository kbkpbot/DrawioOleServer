param([string]$File)
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
. (Join-Path $root 'scripts\_sample.ps1')
if (-not $File) { $File = Get-SampleDiagram $root }
$out = Join-Path $root 'out'
$target = Join-Path $out 'realfile.pptx'
Remove-Item $target -ErrorAction SilentlyContinue
Write-Host "Testing file: $File"
. (Join-Path $PSScriptRoot '_test-run.ps1')
$ppt = New-PowerPointApplication
try {
  $pres = $ppt.Presentations.Add(-1)
  $slide = $pres.Slides.Add(1, 1)
  $shape = $slide.Shapes.AddOLEObject(40, 40, 900, 520, '', $File, 0, 0)
  Write-Host "Inserted: $($shape.Name) ProgID=$($shape.OLEFormat.ProgID)"
  $pres.SaveAs($target, 24)
  $pres.Close()
} finally { $ppt.Quit() }
Add-Type -AssemblyName System.IO.Compression.FileSystem
$z = [IO.Compression.ZipFile]::OpenRead($target)
$emfName = ($z.Entries | Where-Object { $_.FullName -like 'ppt/media/image*.emf' } | Select-Object -First 1).FullName
if (-not $emfName) { throw 'No EMF preview in pptx' }
$e = $z.GetEntry($emfName)
$ms = New-Object System.IO.MemoryStream
$s = $e.Open(); $s.CopyTo($ms); $s.Close(); $z.Dispose()
[IO.File]::WriteAllBytes((Join-Path $out 'realfile-preview.emf'), $ms.ToArray())
Add-Type -AssemblyName System.Drawing
$mf = New-Object System.Drawing.Imaging.Metafile (Join-Path $out 'realfile-preview.emf')
$b = New-Object System.Drawing.Bitmap 1200, 693
$g = [System.Drawing.Graphics]::FromImage($b)
$g.Clear([System.Drawing.Color]::White)
$g.DrawImage($mf, (New-Object System.Drawing.Rectangle 0,0,1200,693))
$b.Save((Join-Path $out 'realfile-preview.png'), [System.Drawing.Imaging.ImageFormat]::Png)
Write-Host "OK $emfName $($ms.Length) bytes -> out/realfile-preview.png"
