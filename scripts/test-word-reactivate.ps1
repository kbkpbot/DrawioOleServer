$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing, System.Windows.Forms, System.IO.Compression, System.IO.Compression.FileSystem
Add-Type @'
using System; using System.Text; using System.Runtime.InteropServices;
public class WordReactivateProbe {
  [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
  public delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc cb, IntPtr l);
  [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] static extern void SwitchToThisWindow(IntPtr h, bool alt);
  [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
  [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
  [DllImport("kernel32.dll")] static extern uint GetCurrentThreadId();
  [DllImport("user32.dll")] static extern bool AttachThreadInput(uint a, uint b, bool attach);
  [DllImport("user32.dll")] static extern bool BringWindowToTop(IntPtr h);
  [DllImport("user32.dll")] static extern bool SetCursorPos(int x, int y);
  [DllImport("user32.dll")] static extern void mouse_event(uint f, uint dx, uint dy, uint d, IntPtr e);
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L,T,R,B; }
  public static IntPtr Find(string cls) {
    IntPtr f = IntPtr.Zero;
    EnumWindows((h,l) => {
      var c = new StringBuilder(128); GetClassName(h, c, 128);
      if (c.ToString() == cls && IsWindowVisible(h)) { f = h; return false; }
      return true;
    }, IntPtr.Zero);
    return f;
  }
  public static bool Focus(IntPtr h) {
    uint pid; uint fgThread = GetWindowThreadProcessId(GetForegroundWindow(), out pid);
    uint me = GetCurrentThreadId();
    AttachThreadInput(me, fgThread, true);
    BringWindowToTop(h); SetForegroundWindow(h); SwitchToThisWindow(h, true);
    AttachThreadInput(me, fgThread, false);
    return GetForegroundWindow() == h;
  }
  public static void Click(int x, int y) {
    SetCursorPos(x, y);
    mouse_event(0x0002, 0, 0, 0, IntPtr.Zero);
    mouse_event(0x0004, 0, 0, 0, IntPtr.Zero);
  }
  public static void DoubleClick(int x, int y) {
    SetCursorPos(x, y);
    for (int i = 0; i < 2; i++) {
      mouse_event(0x0002, 0, 0, 0, IntPtr.Zero);
      mouse_event(0x0004, 0, 0, 0, IntPtr.Zero);
      System.Threading.Thread.Sleep(60);
    }
  }
}
'@
[WordReactivateProbe]::SetProcessDPIAware() | Out-Null
function Stop-Stale {
  Get-CimInstance Win32_Process -Filter "Name='WINWORD.EXE' OR Name='DrawioOleServer.exe'" |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
}
function Get-DocxInfo([string]$docx) {
  $fs = [IO.File]::Open($docx, 'Open', 'Read', 'ReadWrite')
  $ms = New-Object IO.MemoryStream
  try { $fs.CopyTo($ms) } finally { $fs.Dispose() }
  $ms.Position = 0
  $zip = New-Object IO.Compression.ZipArchive($ms, [IO.Compression.ZipArchiveMode]::Read)
  try {
    $bin = $zip.Entries | Where-Object { $_.FullName -like 'word/embeddings/oleObject*.bin' } | Select-Object -First 1
    $emf = $zip.Entries | Where-Object { $_.FullName -like 'word/media/*.emf' } | Select-Object -First 1
    if ($bin -eq $null) { throw 'Missing word/embeddings/oleObject*.bin' }
    if ($emf -eq $null) { throw 'Missing word/media/*.emf' }
    $s = $bin.Open(); $bms = New-Object IO.MemoryStream
    try { $s.CopyTo($bms) } finally { $s.Close() }
    $bytes = $bms.ToArray()
    $sha = [Security.Cryptography.SHA256]::Create()
    $binHash = ([BitConverter]::ToString($sha.ComputeHash($bytes)) -replace '-', '').Substring(0, 12)
    $text = [Text.Encoding]::UTF8.GetString($bytes)
    $m = [regex]::Match($text, '<mxfile[\s\S]*?</mxfile>')
    if (-not $m.Success) {
      $m = [regex]::Match($text, '<mxGraphModel[\s\S]*?</mxGraphModel>')
    }
    if (-not $m.Success) { throw 'Embedded OLE storage has no diagram XML' }
    $xmlHash = ([BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($m.Value))) -replace '-', '').Substring(0, 12)
    return [pscustomobject]@{ BinLength = $bytes.Length; BinHash = $binHash; XmlHash = $xmlHash; EmfLength = $emf.Length }
  } finally { $zip.Dispose() }
}
function Save-Doc([string]$tag) {
  for ($i = 0; $i -lt 5; $i++) {
    try { $script:doc.Save(); return } catch {
      if ($i -eq 4) { throw }
      Start-Sleep -Milliseconds 600
    }
  }
}
$watchdog = New-Object System.Threading.Timer({
  param($s)
  Stop-Stale
  Stop-Process -Id $PID -Force
}, $null, 60000, [Threading.Timeout]::Infinite)
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$fixture = Join-Path $root 'fixtures\word-reactivate.docx'
if (-not (Test-Path $fixture)) { throw "Missing fixture $fixture" }
$work = Join-Path $env:TEMP 'drawio-word-reactivate.docx'
$word = $null
try {
  Stop-Stale
  Start-Sleep -Milliseconds 800
  Copy-Item $fixture $work -Force
  $before = Get-DocxInfo $work
  if ($before.BinLength -lt 1000) { throw "Fixture OLE storage is empty ($($before.BinLength) bytes)" }
  $word = New-Object -ComObject Word.Application
  $word.Visible = $true
  $word.DisplayAlerts = 0
  try { $word.Options.SaveInterval = 0 } catch { }
  try { $word.WindowState = 1 } catch { }
  $script:doc = $word.Documents.Open($work)
  Start-Sleep -Milliseconds 800
  $win = $script:doc.ActiveWindow
  $sh = $script:doc.InlineShapes.Item(1)

  function Open-Editor([string]$tag) {
    for ($k = 0; $k -lt 12 -and -not [WordReactivateProbe]::Focus($win.Hwnd); $k++) {
      Start-Sleep -Milliseconds 200
    }
    Start-Sleep -Milliseconds 400
    $l = 0; $t = 0; $w = 0; $h = 0
    $win.GetPoint([ref]$l, [ref]$t, [ref]$w, [ref]$h, $sh.Range) | Out-Null
    $pt = @([int]($l + $w / 2), [int]($t + $h / 2))
    [WordReactivateProbe]::DoubleClick($pt[0], $pt[1])
    $eh = [IntPtr]::Zero
    for ($i = 0; $i -lt 32 -and $eh -eq [IntPtr]::Zero; $i++) {
      Start-Sleep -Milliseconds 250
      $eh = [WordReactivateProbe]::Find('DrawioOleEditor')
    }
    if ($eh -eq [IntPtr]::Zero) { throw "$tag editor did not open" }
    Write-Host "$tag editor opened hwnd=$eh"
    return $eh
  }

  function Edit-And-Exit([IntPtr]$eh, [string]$tag, [int]$nudge) {
    for ($k = 0; $k -lt 12 -and -not [WordReactivateProbe]::Focus($eh); $k++) {
      Start-Sleep -Milliseconds 200
    }
    Start-Sleep -Milliseconds 1200
    $rc = New-Object WordReactivateProbe+RECT
    [WordReactivateProbe]::GetWindowRect($eh, [ref]$rc) | Out-Null
    [WordReactivateProbe]::Click([int](($rc.L + $rc.R) / 2), [int](($rc.T + $rc.B) / 2))
    Start-Sleep -Milliseconds 500
    [System.Windows.Forms.SendKeys]::SendWait('^a')
    Start-Sleep -Milliseconds 400
    for ($n = 0; $n -lt $nudge; $n++) {
      [System.Windows.Forms.SendKeys]::SendWait('{RIGHT}')
      Start-Sleep -Milliseconds 120
    }
    Start-Sleep -Milliseconds 400
    [System.Windows.Forms.SendKeys]::SendWait('^s')
    for ($i = 0; $i -lt 40 -and [WordReactivateProbe]::Find('DrawioOleEditor') -ne [IntPtr]::Zero; $i++) {
      Start-Sleep -Milliseconds 250
    }
    if ([WordReactivateProbe]::Find('DrawioOleEditor') -ne [IntPtr]::Zero) { throw "$tag editor did not close after Ctrl+S" }
    Start-Sleep -Milliseconds 1800
    Write-Host "$tag editor closed"
  }

  $eh = Open-Editor 'E1'
  Edit-And-Exit $eh 'E1' 3
  Save-Doc 'After1'
  $info1 = Get-DocxInfo $work
  Write-Host "After1 bin=$($info1.BinLength) xml=$($info1.XmlHash) emf=$($info1.EmfLength)"
  if ($info1.BinLength -lt 1000) { throw "First activation save produced empty OLE storage ($($info1.BinLength) bytes)" }
  if ($info1.XmlHash -eq $before.XmlHash) { throw 'First activation edit did not change embedded diagram XML' }

  $eh = Open-Editor 'E2'
  Edit-And-Exit $eh 'E2' 6
  Save-Doc 'After2'
  $info2 = Get-DocxInfo $work
  Write-Host "After2 bin=$($info2.BinLength) xml=$($info2.XmlHash) emf=$($info2.EmfLength)"
  if ($info2.BinLength -lt 1000) { throw "Second activation save produced empty OLE storage ($($info2.BinLength) bytes)" }
  if ($info2.XmlHash -eq $info1.XmlHash) { throw 'Second activation edit did not change embedded diagram XML' }
  Write-Host "OK Word double activation saves edits on first and second activation"
} finally {
  $watchdog.Dispose()
  if ($word -ne $null) { try { $word.Quit(0) } catch { } }
  Stop-Stale
}
