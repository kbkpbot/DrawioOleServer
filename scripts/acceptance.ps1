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

$transientCom = 'Object does not exist|RPC |0x800706BA|InvokeMethodOnNull|Null .*expression|' +
  'PowerPoint COM unavailable|Save-changes dialog did not appear|Integer out of range|' +
  'Cannot invoke method on null|Editor window not found|Editor did not close after|' +
  '\u4E0D\u80FD\u542F\u52A8\u6B64\u5BF9\u8C61\u7684\u6E90\u5E94\u7528\u7A0B\u5E8F|Cannot start the source application'
$stepTimeoutMs = 180000
function Kill-StaleStepProcesses {
  Get-CimInstance Win32_Process -Filter "Name='DrawioOleServer.exe'" |
    Where-Object { $_.ExecutablePath -like "$root\out\*" } |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
  Get-Process POWERPNT, wpp, wps, et -ErrorAction SilentlyContinue |
    Where-Object { $_.Id -and $_.MainWindowTitle -eq '' } |
    ForEach-Object { Stop-Process -Id $_.Id -Force -ErrorAction SilentlyContinue }
}
function Run-Step([string]$rel) {
  Write-Host "=== $rel ==="
  for ($attempt = 1; $attempt -le 3; $attempt++) {
    $global:LASTEXITCODE = 0
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = 'powershell.exe'
    $psi.Arguments = '-NoProfile -ExecutionPolicy Bypass -File "' + (Join-Path $root $rel) + '"'
    $psi.UseShellExecute = $false
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.CreateNoWindow = $true
    $p = [System.Diagnostics.Process]::Start($psi)
    $stdoutTask = $p.StandardOutput.ReadToEndAsync()
    $stderrTask = $p.StandardError.ReadToEndAsync()
    $timedOut = $false
    if (-not $p.WaitForExit($stepTimeoutMs)) {
      $timedOut = $true
      Write-Host "TIMEOUT $rel after $($stepTimeoutMs / 1000)s - killing step and stale Office/OLE processes"
      Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue
      Kill-StaleStepProcesses
    }
    $out = ($stdoutTask.GetAwaiter().GetResult() + "`n" + $stderrTask.GetAwaiter().GetResult()).Trim()
    if ($out) { $out -split "`n" | ForEach-Object { Write-Host $_ } }
    $code = if ($timedOut) { 124 } else { $p.ExitCode }
    $p.Dispose()
    if ($code -eq 0) { return }
    if ($attempt -lt 3 -and (($timedOut) -or ($out -match $transientCom))) {
      Write-Host "RETRY $rel (attempt $($attempt + 1)) after transient Office/WPS error"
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
    Run-Step 'scripts\test-word-resize.ps1'
    Run-Step 'scripts\test-word-edit.ps1'
    Run-Step 'scripts\test-word-reactivate.ps1'
    Run-Step 'scripts\test-excel-and-others.ps1'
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
