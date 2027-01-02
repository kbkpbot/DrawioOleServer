$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
. (Join-Path $root 'scripts\_test-run.ps1')
$report = Join-Path $root 'out\visual-report'
try {
  Invoke-TestSuite -exeArgs @('visual') -timeoutSec 300
} finally {
  $testPid = $global:LastTestProcessId
  if ($testPid -and $testPid -gt 0) {
    $stamp = 'drawio-ole-server-wv2-' + $testPid
    Get-CimInstance Win32_Process -Filter "Name='msedgewebview2.exe'" -ErrorAction SilentlyContinue |
      Where-Object { $_.CommandLine -and $_.CommandLine -like ('*' + $stamp + '*') } |
      ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
    $wv2Dir = Join-Path $env:TEMP $stamp
    if (Test-Path $wv2Dir) { Remove-Item $wv2Dir -Recurse -Force -ErrorAction SilentlyContinue }
  }
  Write-Host ('Visual report: ' + $report)
}
