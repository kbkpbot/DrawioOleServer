$ErrorActionPreference = 'Stop'
$env:DRAWIO_OLE_TEST_AUTOSAVE = '1'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
Get-Process DrawioOleServer, POWERPNT -ErrorAction SilentlyContinue | Stop-Process -Force

function Run-Step([string]$rel) {
  Write-Host "=== $rel ==="
  & (Join-Path $root $rel)
  if ($LASTEXITCODE -ne 0) { throw "FAIL $rel (exit $LASTEXITCODE)" }
}
Run-Step 'scripts\setup-dependencies.ps1'
Run-Step 'build.ps1'
Run-Step 'scripts\register.ps1'
Run-Step 'scripts\verify-registry.ps1'
Run-Step 'scripts\test-clipboard.ps1'
Run-Step 'scripts\test-ppt.ps1'
Get-Process POWERPNT -ErrorAction SilentlyContinue | Stop-Process -Force
Start-Sleep -Milliseconds 500
Run-Step 'scripts\test-ppt-edit.ps1'

Write-Host '=== no-server view ==='
& (Join-Path $root 'scripts\register.ps1') -Unregister
& (Join-Path $root 'scripts\verify-no-server-view.ps1')
if ($LASTEXITCODE -ne 0) { throw 'FAIL verify-no-server-view' }
& (Join-Path $root 'scripts\register.ps1')
if ($LASTEXITCODE -ne 0) { throw 'FAIL re-register' }
Write-Host 'ACCEPTANCE PASS'
