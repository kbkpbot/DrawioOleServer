function New-PowerPointApplication {
  # COM/Office cold-start occasionally returns RPC_E_SERVERCALL_RETRYLATER (0x800706BA).
  $app = $null
  for ($i = 0; $i -lt 5 -and -not $app; $i++) {
    try { $app = New-Object -ComObject PowerPoint.Application }
    catch { Start-Sleep -Seconds 2 }
  }
  if (-not $app) { throw 'PowerPoint COM unavailable' }
  return $app
}

function Invoke-TestSuite([string[]]$exeArgs, [int]$timeoutSec = 180) {
  $root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
  $exe = Join-Path $root 'out\DrawioOleServer.Tests.exe'
  $outLog = Join-Path $env:TEMP 'drawio-ole-test-stdout.log'
  $errLog = Join-Path $env:TEMP 'drawio-ole-test-stderr.log'
  $psi = New-Object System.Diagnostics.ProcessStartInfo
  $psi.FileName = $exe
  $psi.Arguments = ($exeArgs -join ' ')
  $psi.WorkingDirectory = (Join-Path $root 'out')
  $psi.UseShellExecute = $false
  $psi.CreateNoWindow = $true
  $psi.RedirectStandardOutput = $true
  $psi.RedirectStandardError = $true
  $before = @(Get-CimInstance Win32_Process -Filter "Name='DrawioOleServer.exe'" | ForEach-Object { $_.ProcessId })
  $p = [System.Diagnostics.Process]::Start($psi)
  $stdoutTask = $p.StandardOutput.ReadToEndAsync()
  $stderrTask = $p.StandardError.ReadToEndAsync()
  if (-not $p.WaitForExit($timeoutSec * 1000)) {
    $p.Kill()
    $p.WaitForExit(5000) | Out-Null
    Get-CimInstance Win32_Process -Filter "Name='DrawioOleServer.exe'" |
      Where-Object { $before -notcontains $_.ProcessId -and $_.ExecutablePath -like "$root\out\*" } |
      ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
    throw "Test timeout after ${timeoutSec}s: $($exeArgs -join ' ')"
  }
  $stdout = $stdoutTask.GetAwaiter().GetResult()
  $stderr = $stderrTask.GetAwaiter().GetResult()
  $p.WaitForExit()
  [IO.File]::WriteAllText($outLog, $stdout)
  [IO.File]::WriteAllText($errLog, $stderr)
  Write-Output $stdout
  if ($stderr) { Write-Output $stderr }
  if ($p.ExitCode -ne 0 -or $stdout -notmatch 'ALL PASS') {
    throw "Test failed (exit $($p.ExitCode)): $($exeArgs -join ' ')"
  }
}
