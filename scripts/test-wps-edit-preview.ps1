$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing, System.Windows.Forms, System.IO.Compression, System.IO.Compression.FileSystem
Add-Type @'
using System; using System.Text; using System.Runtime.InteropServices;
public class WpsEditProbe {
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
}
'@
[WpsEditProbe]::SetProcessDPIAware() | Out-Null
function Stop-StaleWps {
  Get-CimInstance Win32_Process -Filter "Name='DrawioOleServer.exe' OR Name='wpp.exe' OR Name='wps.exe' OR Name='ksolaunch.exe'" |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
  Get-CimInstance Win32_Process -Filter "Name='msedgewebview2.exe'" -ErrorAction SilentlyContinue |
    Where-Object { $_.CommandLine -and $_.CommandLine -like '*drawio-ole-server-wv2-*' } |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
}
function Get-ZipEntryBytesLocal([string]$path, [string]$pattern) {
  $z = [IO.Compression.ZipFile]::OpenRead($path)
  try {
    $e = $z.Entries | Where-Object { $_.FullName -like $pattern } | Select-Object -First 1
    if (-not $e) { throw "Missing $pattern in $path" }
    $ms = New-Object IO.MemoryStream
    $s = $e.Open(); $s.CopyTo($ms); $s.Close()
    return ,$ms.ToArray()
  } finally { $z.Dispose() }
}
$watchdog = New-Object System.Threading.Timer({ param($s) Stop-StaleWps; Stop-Process -Id $PID -Force }, $null, 120000, [Threading.Timeout]::Infinite)
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$fixture = Join-Path $root 'fixtures\sample.drawio'
if (-not (Test-Path $fixture)) {
  . (Join-Path $root 'scripts\_sample.ps1')
  $fixture = Get-SampleDiagram $root
}
$out = Join-Path $root 'out\wps-edit-preview.pptx'
if (Test-Path $out) { Remove-Item $out -Force }
$log = Join-Path $env:LOCALAPPDATA 'DrawioOleServer\drawio-ole-server.log'
$app = $null
try {
  Stop-StaleWps
  Start-Sleep -Milliseconds 800
  $logStart = if (Test-Path $log) { (Get-Item $log).Length } else { 0 }
  $app = New-Object -ComObject KWPP.Application
  $app.Visible = -1
  $pres = $app.Presentations.Add()
  $slide = $pres.Slides.Add(1, 12)
  $shape = $slide.Shapes.AddOLEObject(40, 40, 900, 520, '', $fixture, 0, 0)
  Start-Sleep -Seconds 2
  $shape.OLEFormat.Activate()
  $eh = [IntPtr]::Zero
  for ($i = 0; $i -lt 60 -and $eh -eq [IntPtr]::Zero; $i++) {
    Start-Sleep -Milliseconds 250
    $eh = [WpsEditProbe]::Find('DrawioOleEditor')
  }
  if ($eh -eq [IntPtr]::Zero) { throw 'WPS editor did not open' }
  for ($k = 0; $k -lt 12 -and -not [WpsEditProbe]::Focus($eh); $k++) { Start-Sleep -Milliseconds 200 }
  Start-Sleep -Seconds 5
  $rc = New-Object WpsEditProbe+RECT
  [WpsEditProbe]::GetWindowRect($eh, [ref]$rc) | Out-Null
  [WpsEditProbe]::Click([int](($rc.L + $rc.R) / 2), [int](($rc.T + $rc.B) / 2))
  Start-Sleep -Milliseconds 500
  [System.Windows.Forms.SendKeys]::SendWait('^a')
  Start-Sleep -Milliseconds 400
  for ($n = 0; $n -lt 5; $n++) {
    [System.Windows.Forms.SendKeys]::SendWait('{RIGHT}')
    Start-Sleep -Milliseconds 120
  }
  Start-Sleep -Milliseconds 400
  [System.Windows.Forms.SendKeys]::SendWait('^s')
  for ($i = 0; $i -lt 40 -and [WpsEditProbe]::Find('DrawioOleEditor') -ne [IntPtr]::Zero; $i++) {
    Start-Sleep -Milliseconds 250
  }
  if ([WpsEditProbe]::Find('DrawioOleEditor') -ne [IntPtr]::Zero) { throw 'WPS editor did not close after Ctrl+S' }
  Start-Sleep -Milliseconds 2500
  $fs = [IO.File]::Open($log, 'Open', 'Read', 'ReadWrite')
  try {
    [void]$fs.Seek($logStart, [IO.SeekOrigin]::Begin)
    $ms = New-Object IO.MemoryStream
    $fs.CopyTo($ms)
    $segment = [Text.Encoding]::UTF8.GetString($ms.ToArray())
  } finally { $fs.Dispose() }
  if ($segment -notmatch 'EDITOR SAVED') { throw 'Server did not save editor result for WPS' }
  if ($segment -notmatch 'SaveStorageNow: wrote') { throw 'Server did not write edited XML to storage' }
  if ($segment -notmatch 'OnShowWindow\(False\)') { throw 'WPS edit exit did not notify OnShowWindow(false)' }
  $idx = $segment.IndexOf('OnEditorClosed: SendOnClose')
  if ($idx -lt 0) { throw 'WPS edit exit did not send SendOnClose' }
  $tail = $segment.Substring($idx)
  if ($tail -notmatch 'IOleObject\.Unadvise' -and $tail -notmatch 'IDataObject\.DUnadvise') {
    throw 'WPS did not leave editing state (no Unadvise after SendOnClose)'
  }
  # Close without save/discard (no NotifyChanged path): OnEditorClosed must still send
  # OnShowWindow(false) before SendOnClose so WPS does not keep the grey editing placeholder.
  Start-Sleep -Milliseconds 500
  $logMark2 = if (Test-Path $log) { (Get-Item $log).Length } else { 0 }
  $shape.OLEFormat.Activate()
  $eh2 = [IntPtr]::Zero
  for ($i = 0; $i -lt 60 -and $eh2 -eq [IntPtr]::Zero; $i++) {
    Start-Sleep -Milliseconds 250
    $eh2 = [WpsEditProbe]::Find('DrawioOleEditor')
  }
  if ($eh2 -eq [IntPtr]::Zero) { throw 'WPS editor did not reopen' }
  for ($k = 0; $k -lt 12 -and -not [WpsEditProbe]::Focus($eh2); $k++) { Start-Sleep -Milliseconds 200 }
  Start-Sleep -Seconds 3
  [System.Windows.Forms.SendKeys]::SendWait('%{F4}')
  for ($i = 0; $i -lt 40 -and [WpsEditProbe]::Find('DrawioOleEditor') -ne [IntPtr]::Zero; $i++) {
    Start-Sleep -Milliseconds 250
  }
  if ([WpsEditProbe]::Find('DrawioOleEditor') -ne [IntPtr]::Zero) { throw 'WPS editor did not close after Alt+F4' }
  Start-Sleep -Milliseconds 2500
  $fs2 = [IO.File]::Open($log, 'Open', 'Read', 'ReadWrite')
  try {
    [void]$fs2.Seek($logMark2, [IO.SeekOrigin]::Begin)
    $ms2 = New-Object IO.MemoryStream
    $fs2.CopyTo($ms2)
    $segment2 = [Text.Encoding]::UTF8.GetString($ms2.ToArray())
  } finally { $fs2.Dispose() }
  if ($segment2 -match 'EDITOR SAVED') { throw 'Unexpected save during close-without-save check' }
  if ($segment2 -notmatch 'OnShowWindow\(False\)') { throw 'Closing WPS editor without save did not send OnShowWindow(false)' }
  $idx2 = $segment2.IndexOf('OnEditorClosed: SendOnClose')
  if ($idx2 -lt 0) { throw 'Closing WPS editor without save did not send SendOnClose' }
  $tail2 = $segment2.Substring($idx2)
  if ($tail2 -notmatch 'IOleObject\.Unadvise' -and $tail2 -notmatch 'IDataObject\.DUnadvise') {
    throw 'WPS did not leave editing state on close without save (no Unadvise after SendOnClose)'
  }
  $pres.SaveAs($out, 24)
  try { $pres.Close() } catch { }
  $bin = Get-ZipEntryBytesLocal $out 'ppt/embeddings/oleObject*.bin'
  $emf = Get-ZipEntryBytesLocal $out 'ppt/media/image*.emf'
  if ($bin.Length -lt 1000 -or $emf.Length -lt 100) { throw "Saved WPS pptx missing OLE data (bin=$($bin.Length) emf=$($emf.Length))" }
  $txt = [Text.Encoding]::UTF8.GetString($bin)
  if ($txt -notmatch '<mxfile' -and $txt -notmatch '<mxGraphModel') { throw 'Saved OLE storage has no diagram XML' }
  Write-Host "OK WPS edit/exit leaves editing state and refreshes preview (bin=$($bin.Length) emf=$($emf.Length))"
} finally {
  $watchdog.Dispose()
  if ($app -ne $null) { try { $app.Quit() } catch { } }
  Stop-StaleWps
}
