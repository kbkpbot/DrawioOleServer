param([string]$File)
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
. (Join-Path $root 'scripts\_sample.ps1')
if (-not $File) { $File = Get-SampleDiagram $root }
$out = Join-Path $root 'out'
$target = Join-Path $out 'realfile.pptx'
Invoke-SafeRemove @($target)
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
[IO.File]::WriteAllBytes((Join-Path $out 'realfile-preview.emf'), (Get-ZipEntryBytes $target 'ppt/media/image*.emf'))
Add-Type -AssemblyName System.Drawing
$mf = New-Object System.Drawing.Imaging.Metafile (Join-Path $out 'realfile-preview.emf')
$b = New-Object System.Drawing.Bitmap 1200, 693
$g = [System.Drawing.Graphics]::FromImage($b)
$g.Clear([System.Drawing.Color]::White)
$g.DrawImage($mf, (New-Object System.Drawing.Rectangle 0,0,1200,693))
$b.Save((Join-Path $out 'realfile-preview.png'), [System.Drawing.Imaging.ImageFormat]::Png)
Write-Host "OK ppt/media/image1.emf $((Get-Item (Join-Path $out 'realfile-preview.emf')).Length) bytes -> out/realfile-preview.png"
