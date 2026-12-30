$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
Get-CimInstance Win32_Process -Filter "Name='DrawioOleServer.exe'" |
  Where-Object { $_.ExecutablePath -like "$root\out\*" } |
  ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }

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
Run-Step 'scripts\test-ppt-edit.ps1'
$sample = Get-ChildItem (Join-Path $root '*.drawio') -ErrorAction SilentlyContinue | Select-Object -First 1
if ($sample) {
  & (Join-Path $root 'out\DrawioOleServer.Tests.exe') realfile $sample.FullName
  if ($LASTEXITCODE -ne 0) { throw 'FAIL real-file unit test' }
  Run-Step 'scripts\test-real-file.ps1'
  Run-Step 'scripts\test-wps.ps1'
  Run-Step 'scripts\test-close-editor.ps1'
  Run-Step 'scripts\test-close-editor-wps.ps1'
  Run-Step 'scripts\test-reopen-editor.ps1'
  Run-Step 'scripts\test-reopen-editor-wps.ps1'
  Run-Step 'scripts\test-x-click.ps1'
}

Write-Host '=== no-server view ==='
& (Join-Path $root 'scripts\register.ps1') -Unregister
& (Join-Path $root 'scripts\verify-no-server-view.ps1')
if ($LASTEXITCODE -ne 0) { throw 'FAIL verify-no-server-view' }
& (Join-Path $root 'scripts\register.ps1')
if ($LASTEXITCODE -ne 0) { throw 'FAIL re-register' }
Write-Host 'ACCEPTANCE PASS'
