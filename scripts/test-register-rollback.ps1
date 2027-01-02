$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$clsid = '{9C4A6E10-3B7D-4F25-8A91-2E6D5B8C0F13}'
$handler = '{2F1A9E40-8B31-4C7D-9E52-6A1B3C4D5E60}'
$oleHandler = '{C8B2E4D0-7A1F-4C6B-9E3A-5D2F1B8C7A11}'
$base = 'HKCU:\Software\Classes'
$wasRegistered = Test-Path (Join-Path $base "CLSID\$clsid")
try {
  & (Join-Path $root 'scripts\register.ps1')
  if (-not $?) { throw 'register failed' }
  & (Join-Path $root 'scripts\verify-registry.ps1')
  if (-not $?) { throw 'verify-registry failed' }
  # Registering without the experimental handler must remove its stale CLSID key.
  & (Join-Path $root 'scripts\register.ps1') -UseCustomHandler
  if (-not $?) { throw 'register -UseCustomHandler failed' }
  & (Join-Path $root 'scripts\register.ps1')
  if (-not $?) { throw 'register default failed' }
  & (Join-Path $root 'scripts\verify-registry.ps1')
  if (-not $?) { throw 'verify-registry after default failed' }
  & (Join-Path $root 'scripts\register.ps1') -Unregister
  if (-not $?) { throw 'unregister failed' }
  foreach ($rel in @("CLSID\$clsid", "CLSID\$handler", "CLSID\$oleHandler", 'DrawioOle.Document')) {
    if (Test-Path (Join-Path $base $rel)) { throw "Unregister left orphan key: $base\$rel" }
  }
  $assoc = Join-Path $base '.drawio'
  if (Test-Path $assoc) {
    $k = Get-ItemProperty $assoc -ErrorAction SilentlyContinue
    if ($k.'(default)' -eq 'DrawioOle.Document') { throw 'Unregister left .drawio association owned by DrawioOle.Document' }
    if ($k.PersistentHandler -eq $handler) { throw 'Unregister left .drawio PersistentHandler' }
  }
  & (Join-Path $root 'scripts\register.ps1')
  if (-not $?) { throw 're-register failed' }
  & (Join-Path $root 'scripts\verify-registry.ps1')
  if (-not $?) { throw 'verify-registry after re-register failed' }
  Write-Host 'OK clean unregister/register rollback'
} finally {
  if ($wasRegistered) {
    & (Join-Path $root 'scripts\register.ps1') | Out-Null
  } else {
    & (Join-Path $root 'scripts\register.ps1') -Unregister | Out-Null
  }
}
