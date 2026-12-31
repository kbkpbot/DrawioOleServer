function Invoke-TestSuite([string[]]$exeArgs, [int]$timeoutSec = 180) {
  $root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
  $exe = Join-Path $root 'out\DrawioOleServer.Tests.exe'
  $outLog = Join-Path $env:TEMP 'drawio-ole-test-stdout.log'
  $errLog = Join-Path $env:TEMP 'drawio-ole-test-stderr.log'
  $p = Start-Process -FilePath $exe -ArgumentList $exeArgs -WorkingDirectory (Join-Path $root 'out') `
    -PassThru -WindowStyle Hidden -RedirectStandardOutput $outLog -RedirectStandardError $errLog
  if (-not $p.WaitForExit($timeoutSec * 1000)) {
    Stop-Process -Id $p.ProcessId -Force -ErrorAction SilentlyContinue
    $p.WaitForExit(5000) | Out-Null
    Get-Content $outLog -ErrorAction SilentlyContinue
    Get-Content $errLog -ErrorAction SilentlyContinue
    throw "Test timeout after ${timeoutSec}s: $($exeArgs -join ' ')"
  }
  $p.Refresh()
  Get-Content $outLog -ErrorAction SilentlyContinue
  Get-Content $errLog -ErrorAction SilentlyContinue
  if ($null -ne $p.ExitCode -and $p.ExitCode -ne 0) {
    throw "Test failed (exit $($p.ExitCode)): $($exeArgs -join ' ')"
  }
}
