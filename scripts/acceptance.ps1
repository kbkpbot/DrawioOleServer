$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
. (Join-Path $root 'scripts\_test-run.ps1')
$clsidKey = 'HKCU:\Software\Classes\CLSID\{9C4A6E10-3B7D-4F25-8A91-2E6D5B8C0F13}'
$wasRegistered = Test-Path $clsidKey
Get-CimInstance Win32_Process -Filter "Name='DrawioOleServer.exe'" |
  Where-Object { $_.ProcessId -and $_.ExecutablePath -like "$root\out\*" } |
  ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
# Headless Office hosts left by earlier automation would not inherit DRAWIO_OLE_DIAG=1.
Get-Process POWERPNT, wpp -ErrorAction SilentlyContinue |
  Where-Object { $_.Id -and $_.MainWindowTitle -eq '' } |
  ForEach-Object { Stop-Process -Id $_.Id -Force -ErrorAction SilentlyContinue }
$logFile = Join-Path (Join-Path $env:LOCALAPPDATA 'DrawioOleServer') 'drawio-ole-server.log'
if (Test-Path $logFile) { Remove-Item $logFile -Force -ErrorAction SilentlyContinue }

$transientCom = 'Object does not exist|RPC |0x800706BA|InvokeMethodOnNull|Null .*expression|PowerPoint COM unavailable|Save-changes dialog did not appear'
function Run-Step([string]$rel) {
  Write-Host "=== $rel ==="
  for ($attempt = 1; $attempt -le 3; $attempt++) {
    $global:LASTEXITCODE = 0
    $out = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $root $rel) 2>&1
    $out | ForEach-Object { Write-Host $_ }
    $code = $LASTEXITCODE
    if ($code -eq 0) { return }
    if ($attempt -lt 3 -and (($out -join "`n") -match $transientCom)) {
      Write-Host "RETRY $rel (attempt $($attempt + 1)) after transient Office COM error"
      Start-Sleep -Seconds 2
      continue
    }
    throw "FAIL $rel (exit $code)"
  }
}

try {
  Run-Step 'scripts\setup-dependencies.ps1'
  Run-Step 'build.ps1'
  Run-Step 'scripts\verify-offline.ps1'
  Run-Step 'scripts\register.ps1'
  Run-Step 'scripts\verify-registry.ps1'
  # Run before any other Office automation so the COM-launched server inherits
  # DRAWIO_OLE_DIAG=1 and Chromium writes its net-log for content verification.
  Run-Step 'scripts\verify-offline-traffic.ps1'
  Run-Step 'scripts\test-clipboard.ps1'
  . (Join-Path $root 'scripts\_test-run.ps1')
  Invoke-TestSuite @('editprop')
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
    Run-Step 'scripts\test-close-prompt.ps1'
    Run-Step 'scripts\test-editor-edit-propagation.ps1'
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
