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
. (Join-Path $root 'scripts\_test-run.ps1')
. (Join-Path $root 'scripts\_sample.ps1')
if (-not (Test-Path 'HKCU:\Software\Classes\KWPP.Application')) {
  Write-Host 'SKIP WPS test (KWPP.Application not registered)'
  exit 0
}
$sample = Get-Item (Get-SampleDiagram $root)
if (-not $sample) { Write-Host 'SKIP WPS test (no .drawio sample)'; exit 0 }
$out = Join-Path $root 'out\wps-test.pptx'
Invoke-SafeRemove @($out)
$wpp = New-Object -ComObject KWPP.Application
try {
  $pres = $wpp.Presentations.Add()
  $slide = $pres.Slides.Add(1, 12)
  $shape = $slide.Shapes.AddOLEObject(40, 40, 900, 520, '', $sample.FullName, 0, 0)
  $progId = $shape.OLEFormat.ProgID
  if ($progId -ne 'DrawioOle.Document') { throw "WPS inserted ProgID=$progId instead of DrawioOle.Document" }
  $pres.SaveAs($out, 24)
  $pres.Close()
} finally {
  try { $wpp.Quit() } catch { }
  Stop-OleTestHosts
}
Add-Type -AssemblyName System.IO.Compression.FileSystem
$z = [IO.Compression.ZipFile]::OpenRead($out)
$emf = $z.Entries | Where-Object { $_.FullName -like 'ppt/media/image*.emf' } | Select-Object -First 1
$entry = $z.GetEntry('ppt/slides/slide1.xml')
$sr = New-Object System.IO.StreamReader($entry.Open())
$s = $sr.ReadToEnd(); $sr.Close()
$z.Dispose()
if (-not $emf) { throw 'No EMF preview in WPS pptx' }
if ($s -match 'showAsIcon="1"') { throw 'WPS inserted as icon' }
Write-Host "OK WPS ProgID=DrawioOle.Document, preview=$($emf.FullName) $($emf.Length) bytes"
