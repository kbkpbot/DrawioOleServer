param([switch]$Machine, [switch]$UseCustomHandler, [string]$ExePath)
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$base = if ($Machine) { 'HKLM:\SOFTWARE\Classes' } else { 'HKCU:\Software\Classes' }
$clsid = '{9C4A6E10-3B7D-4F25-8A91-2E6D5B8C0F13}'
$handler = '{2F1A9E40-8B31-4C7D-9E52-6A1B3C4D5E60}'
$oleHandler = '{C8B2E4D0-7A1F-4C6B-9E3A-5D2F1B8C7A11}'
if (-not $ExePath) { $ExePath = Join-Path $root 'out\DrawioOleServer.exe' }
$exe = "`"$ExePath`""
$dll = "`"$((Join-Path (Split-Path -Parent $ExePath) 'DrawioOleHandler.dll'))`""
$handlerExpected = if ($UseCustomHandler) { $dll } else { 'ole32.dll' }
$checks = @(
  @{ P = "CLSID\$clsid"; N = '(default)'; V = 'Draw.io Diagram' },
  @{ P = "CLSID\$clsid\LocalServer32"; N = '(default)'; V = $exe },
  @{ P = "CLSID\$clsid\InprocHandler32"; N = '(default)'; V = $handlerExpected },
  @{ P = "CLSID\$clsid\ProgID"; N = '(default)'; V = 'DrawioOle.Document' },
  @{ P = "CLSID\$clsid\Insertable"; N = '(default)'; V = '' },
  @{ P = "CLSID\$clsid\MiscStatus"; N = '(default)'; V = '0' },
  @{ P = "CLSID\$clsid\MiscStatus\1"; N = '(default)'; V = '655376' },
  @{ P = "CLSID\$clsid"; N = 'DefaultExtension'; V = '.drawio,Draw.io Diagram (.drawio)' },
  @{ P = "CLSID\$clsid\AuxUserType"; N = '2'; V = 'Draw.io' },
  @{ P = "CLSID\$clsid\AuxUserType"; N = '3'; V = 'Draw.io Diagram' },
  @{ P = "CLSID\$clsid\Implemented Categories\{000C0118-0000-0000-C000-000000000046}"; N = '(default)'; V = '' },
  @{ P = "CLSID\$clsid\DefaultIcon"; N = '(default)'; V = "$exe,0" },
  @{ P = "CLSID\$clsid\Verb\0"; N = '(default)'; V = '&Edit' },
  @{ P = "CLSID\$clsid\Verb\1"; N = '(default)'; V = '&Open' },
  @{ P = "DrawioOle.Document"; N = '(default)'; V = 'Draw.io Diagram' },
  @{ P = "DrawioOle.Document\CLSID"; N = '(default)'; V = $clsid },
  @{ P = "DrawioOle.Document\Insertable"; N = '(default)'; V = '' },
  @{ P = "DrawioOle.Document\DocObject"; N = '(default)'; V = '0' },
  @{ P = "DrawioOle.Document\protocol\StdFileEditing\server"; N = '(default)'; V = $exe },
  @{ P = "DrawioOle.Document\protocol\StdFileEditing\verb\0"; N = '(default)'; V = '&Edit' },
  @{ P = ".drawio"; N = '(default)'; V = 'DrawioOle.Document' },
  @{ P = ".drawio"; N = 'PersistentHandler'; V = $handler },
  @{ P = "CLSID\$handler"; N = '(default)'; V = 'Draw.io Persistent Handler' },
  @{ P = "CLSID\$handler\PersistentAddinsRegistered\{89BCB740-6119-101A-BCB7-00DD010655AF}"; N = '(default)'; V = $clsid }
)
if ($UseCustomHandler) {
  $checks += @(
    @{ P = "CLSID\$oleHandler"; N = '(default)'; V = 'Draw.io OLE Handler' },
    @{ P = "CLSID\$oleHandler\InprocServer32"; N = '(default)'; V = $dll },
    @{ P = "CLSID\$oleHandler\InprocServer32"; N = 'ThreadingModel'; V = 'Apartment' }
  )
}
$failed = 0
foreach ($c in $checks) {
  $key = Join-Path $base $c.P
  if (-not (Test-Path $key)) { Write-Host "MISSING KEY $key"; $failed++; continue }
  $v = (Get-ItemProperty -Path $key -Name $c.N -ErrorAction SilentlyContinue).($c.N)
  if ($v -cne $c.V) { Write-Host "MISMATCH $key : [$v] expected [$($c.V)]"; $failed++ }
}
if (-not $UseCustomHandler -and (Test-Path (Join-Path $base "CLSID\$oleHandler"))) {
  Write-Host "MISMATCH stale custom handler key exists: $base\CLSID\$oleHandler"
  $failed++
}
if ($failed -ne 0) { throw "Registry verification failed: $failed" }
Write-Host 'REGISTRY OK'
