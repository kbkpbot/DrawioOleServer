$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
. (Join-Path $PSScriptRoot '_test-run.ps1')
$worker = Join-Path $PSScriptRoot 'test-close-prompt-case.ps1'
function Clear-StaleHosts {
  Get-CimInstance Win32_Process -Filter "Name='POWERPNT.EXE' OR Name='DrawioOleServer.exe'" |
    Where-Object { $_.CommandLine -match 'Automation|-Embedding' } |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
  Stop-OleTestHosts $root
  Start-Sleep -Milliseconds 700
}
Clear-StaleHosts
foreach ($case in @('Yes', 'No', 'Cancel')) {
  Clear-StaleHosts
  $psi = New-Object System.Diagnostics.ProcessStartInfo
  $psi.FileName = 'powershell.exe'
  $psi.Arguments = '-NoProfile -ExecutionPolicy Bypass -File "' + $worker + '" -Case ' + $case
  $psi.UseShellExecute = $false
  $psi.RedirectStandardOutput = $true
  $psi.RedirectStandardError = $true
  $psi.CreateNoWindow = $true
  $p = [System.Diagnostics.Process]::Start($psi)
  $outTask = $p.StandardOutput.ReadToEndAsync()
  $errTask = $p.StandardError.ReadToEndAsync()
  if (-not $p.WaitForExit(120000)) {
    Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue
    Get-Process POWERPNT -ErrorAction SilentlyContinue | ForEach-Object { Stop-Process -Id $_.Id -Force -ErrorAction SilentlyContinue }
    Clear-StaleHosts
    throw "TIMEOUT close-prompt case $case"
  }
  $out = ($outTask.GetAwaiter().GetResult() + "`n" + $errTask.GetAwaiter().GetResult()).Trim()
  if ($out) { $out -split "`n" | ForEach-Object { Write-Host $_ } }
  if ($p.ExitCode -ne 0) {
    Clear-StaleHosts
    throw "FAIL close-prompt case $case (exit $($p.ExitCode))"
  }
  $p.Dispose()
}
