$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
. (Join-Path $root 'scripts\_test-run.ps1')
$clsidKey = 'HKCU:\Software\Classes\CLSID\{9C4A6E10-3B7D-4F25-8A91-2E6D5B8C0F13}'
$wasRegistered = Test-Path $clsidKey
Get-CimInstance Win32_Process -Filter "Name='DrawioOleServer.exe'" |
  Where-Object { $_.ExecutablePath -like "$root\out\*" } |
  ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
$logFile = Join-Path (Join-Path $env:LOCALAPPDATA 'DrawioOleServer') 'drawio-ole-server.log'
if (Test-Path $logFile) { Remove-Item $logFile -Force -ErrorAction SilentlyContinue }

function Run-Step([string]$rel) {
  Write-Host "=== $rel ==="
  $global:LASTEXITCODE = 0
  & (Join-Path $root $rel)
  if ($LASTEXITCODE -ne 0) { throw "FAIL $rel (exit $LASTEXITCODE)" }
}

try {
  Run-Step 'scripts\setup-dependencies.ps1'
  Run-Step 'build.ps1'
  Run-Step 'scripts\verify-offline.ps1'
  Run-Step 'scripts\register.ps1'
  Run-Step 'scripts\verify-registry.ps1'
  Run-Step 'scripts\test-clipboard.ps1'
  Run-Step 'scripts\test-ppt.ps1'
  Run-Step 'scripts\test-ppt-edit.ps1'
  $sample = Get-ChildItem (Join-Path $root '*.drawio') -ErrorAction SilentlyContinue |
    Where-Object { $_.BaseName -notmatch '\.' } | Select-Object -First 1
  if (-not $sample) { $sample = Get-ChildItem (Join-Path $root '*.drawio') -ErrorAction SilentlyContinue | Select-Object -First 1 }
  if ($sample) {
    Invoke-TestSuite @('realfile', $sample.FullName)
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
} finally {
  # Restore the registration state that existed before acceptance ran.
  if (-not $wasRegistered) {
    if (Test-Path $clsidKey) { & (Join-Path $root 'scripts\register.ps1') -Unregister }
  } elseif (-not (Test-Path $clsidKey)) {
    & (Join-Path $root 'scripts\register.ps1')
  }
}
