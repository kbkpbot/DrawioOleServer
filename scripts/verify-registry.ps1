$ErrorActionPreference = 'Stop'
$base = 'HKCU:\Software\Classes'
$clsid = '{9C4A6E10-3B7D-4F25-8A91-2E6D5B8C0F13}'
$checks = @(
  @{ P = "CLSID\$clsid"; N = '(default)'; V = 'Draw.io Diagram' },
  @{ P = "CLSID\$clsid\LocalServer32"; N = '(default)'; V = 'DrawioOleServer.exe' },
  @{ P = "CLSID\$clsid\InprocHandler32"; N = '(default)'; V = 'ole32.dll' },
  @{ P = "CLSID\$clsid\ProgID"; N = '(default)'; V = 'DrawioOle.Document' },
  @{ P = "CLSID\$clsid\Insertable"; N = '(default)'; V = '' },
  @{ P = "CLSID\$clsid\MiscStatus\1"; N = '(default)'; V = '131089' },
  @{ P = "CLSID\$clsid\DefaultIcon"; N = '(default)'; V = 'DrawioOleServer.exe",0' },
  @{ P = "CLSID\$clsid\Verb\0"; N = '(default)'; V = '&Edit' },
  @{ P = "CLSID\$clsid\Verb\1"; N = '(default)'; V = '&Open' },
  @{ P = "DrawioOle.Document\CLSID"; N = '(default)'; V = $clsid }
)
$failed = 0
foreach ($c in $checks) {
  $key = Join-Path $base $c.P
  if (-not (Test-Path $key)) { Write-Host "MISSING KEY $key"; $failed++; continue }
  $v = (Get-ItemProperty -Path $key -Name $c.N -ErrorAction SilentlyContinue).($c.N)
  if ($v -notlike "*$($c.V)*") { Write-Host "MISMATCH $key : [$v] expected like [$($c.V)]"; $failed++ }
}
if ($failed -ne 0) { throw "Registry verification failed: $failed" }
Write-Host 'REGISTRY OK'
