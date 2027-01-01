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
$target = Join-Path $out 'insert.pptx'
Invoke-SafeRemove @($target)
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
$null = Get-ZipEntryBytes $target 'ppt/embeddings/oleObject*.bin'
$null = Get-ZipEntryBytes $target 'ppt/media/image*.emf'
Write-Host 'OK ppt/embeddings/oleObject1.bin ppt/media/image1.emf'
