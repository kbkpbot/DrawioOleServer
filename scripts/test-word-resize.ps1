param([switch]$Inner)
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$sentinel = Join-Path $env:TEMP 'word-resize.ok'
function Stop-StaleWord {
  Get-CimInstance Win32_Process -Filter "Name='WINWORD.EXE'" |
    Where-Object { $_.CommandLine -match 'Automation|-Embedding' } |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
}
if (-not $Inner) {
  if (Test-Path -LiteralPath $sentinel) { Remove-Item -LiteralPath $sentinel -Force }
  $psi = New-Object System.Diagnostics.ProcessStartInfo
  $psi.FileName = 'powershell.exe'
  $psi.Arguments = '-NoProfile -ExecutionPolicy Bypass -File "' + $PSCommandPath + '" -Inner'
  $psi.UseShellExecute = $false
  $psi.RedirectStandardOutput = $true
  $psi.RedirectStandardError = $true
  $psi.CreateNoWindow = $true
  $p = [System.Diagnostics.Process]::Start($psi)
  $outTask = $p.StandardOutput.ReadToEndAsync()
  $errTask = $p.StandardError.ReadToEndAsync()
  $timedOut = -not $p.WaitForExit(60000)
  # Word OLE teardown can hang; always terminate child and automation Word host.
  Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue
  Stop-StaleWord
  $ok = Test-Path -LiteralPath $sentinel
  if ($ok) { Remove-Item -LiteralPath $sentinel -Force }
  if (-not $ok) {
    $out = ($outTask.GetAwaiter().GetResult() + "`n" + $errTask.GetAwaiter().GetResult()).Trim()
    if ($out) { $out -split "`n" | ForEach-Object { Write-Host $_ } }
    $reason = if ($timedOut) { ' (timeout 60s)' } else { '' }
    throw "Word OLE resize test failed$reason"
  }
  Write-Host 'OK Word OLE preview resizes to 400x240 pt'
  $p.Dispose()
  exit 0
}

Stop-StaleWord
$word = New-Object -ComObject Word.Application
$word.Visible = $true
$word.DisplayAlerts = 0
$doc = $word.Documents.Add()
$shape = $doc.InlineShapes.AddOLEObject('DrawioOle.Document')
if ($shape.Width -le 0 -or $shape.Height -le 0) { throw 'Word OLE preview has invalid initial size' }
$shape.LockAspectRatio = 0
$shape.Width = 400
$shape.Height = 240
Start-Sleep -Milliseconds 500
if ([math]::Abs($shape.Width - 400) -gt 1 -or [math]::Abs($shape.Height - 240) -gt 1) {
  throw "Word OLE preview did not resize: $($shape.Width)x$($shape.Height)"
}
[IO.File]::WriteAllText($sentinel, 'OK')
Stop-Process -Id $PID -Force
