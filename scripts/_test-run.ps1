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

function Get-ZipEntryBytes([string]$path, [string]$pattern) {
  Add-Type -AssemblyName System.IO.Compression.FileSystem
  $z = [IO.Compression.ZipFile]::OpenRead($path)
  try {
    $e = $z.Entries | Where-Object { $_.FullName -like $pattern } | Select-Object -First 1
    if (-not $e) { throw "Missing $pattern in $path" }
    $ms = New-Object IO.MemoryStream
    $s = $e.Open(); $s.CopyTo($ms); $s.Close()
    return ,$ms.ToArray()
  } finally { $z.Dispose() }
}

function Find-OleEditorWindow {
  if (-not ('OleEditorFinder' -as [type])) {
    Add-Type @'
using System; using System.Text; using System.Runtime.InteropServices;
public class OleEditorFinder {
  public delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr l);
  [DllImport("user32.dll")] public static extern int GetClassName(IntPtr h, StringBuilder sb, int n);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  public static IntPtr Find() {
    IntPtr f = IntPtr.Zero;
    EnumWindows((h,l)=>{ var c=new StringBuilder(128); GetClassName(h,c,128);
      if (c.ToString()=="DrawioOleEditor" && IsWindowVisible(h)) { f=h; return false; } return true; }, IntPtr.Zero);
    return f;
  }
}
'@
  }
  return [OleEditorFinder]::Find()
}

function Stop-ProcessTree([int]$ProcessId) {
  $children = @(Get-CimInstance Win32_Process -Filter "ParentProcessId=$ProcessId" -ErrorAction SilentlyContinue)
  foreach ($child in $children) {
    Stop-ProcessTree -ProcessId $child.ProcessId
  }
  Stop-Process -Id $ProcessId -Force -ErrorAction SilentlyContinue
}

function Stop-OleTestHosts([string]$root) {
  $servers = @(Get-CimInstance Win32_Process -Filter "Name='DrawioOleServer.exe'" -ErrorAction SilentlyContinue |
    Where-Object { (-not $root) -or ($_.ExecutablePath -like "$root\out\*") -or ($_.CommandLine -like "*$root\out\*") })
  foreach ($s in $servers) {
    Stop-ProcessTree -ProcessId $s.ProcessId
  }
  Get-CimInstance Win32_Process -Filter "Name='msedgewebview2.exe'" -ErrorAction SilentlyContinue |
    Where-Object { $_.CommandLine -and $_.CommandLine -like '*drawio-ole-server-wv2-*' } |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
  Get-ChildItem (Join-Path $env:TEMP 'drawio-ole-server-wv2-*') -Directory -ErrorAction SilentlyContinue | ForEach-Object {
    $pidText = $_.Name -replace '^drawio-ole-server-wv2-',''
    $pidVal = 0
    if ([int]::TryParse($pidText, [ref]$pidVal) -and -not (Get-Process -Id $pidVal -ErrorAction SilentlyContinue)) {
      Remove-Item $_.FullName -Recurse -Force -ErrorAction SilentlyContinue
    }
  }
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
  $oldDiag = $env:DRAWIO_OLE_DIAG
  $env:DRAWIO_OLE_DIAG = '1' # enables __oleEditorUi test hook and JS error forwarding
  try {
    $p = [System.Diagnostics.Process]::Start($psi)
    $global:LastTestProcessId = $p.Id
    $stdoutTask = $p.StandardOutput.ReadToEndAsync()
    $stderrTask = $p.StandardError.ReadToEndAsync()
    if (-not $p.WaitForExit($timeoutSec * 1000)) {
      Stop-ProcessTree -ProcessId $p.Id
      $p.WaitForExit(5000) | Out-Null
      Get-CimInstance Win32_Process -Filter "Name='DrawioOleServer.exe'" |
        Where-Object { $before -notcontains $_.ProcessId } |
        ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
      throw "Test timeout after ${timeoutSec}s: $($exeArgs -join ' ')"
    }
    $stdout = $stdoutTask.GetAwaiter().GetResult()
    $stderr = $stderrTask.GetAwaiter().GetResult()
    $p.WaitForExit()
  } finally {
    if ($null -eq $oldDiag) { Remove-Item Env:DRAWIO_OLE_DIAG -ErrorAction SilentlyContinue }
    else { $env:DRAWIO_OLE_DIAG = $oldDiag }
  }
  [IO.File]::WriteAllText($outLog, $stdout)
  [IO.File]::WriteAllText($errLog, $stderr)
  Write-Output $stdout
  if ($stderr) { Write-Output $stderr }
  if ($p.ExitCode -ne 0 -or $stdout -notmatch 'ALL PASS') {
    throw "Test failed (exit $($p.ExitCode)): $($exeArgs -join ' ')"
  }
}
