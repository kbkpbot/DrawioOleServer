$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
Add-Type @'
using System; using System.Text; using System.Runtime.InteropServices;
public class OfficeOtherUI {
  public delegate bool E(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumWindows(E cb, IntPtr l);
  [DllImport("user32.dll")] public static extern int GetClassName(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern void SwitchToThisWindow(IntPtr h, bool alt);
  [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
  [DllImport("user32.dll")] public static extern void mouse_event(uint f, uint dx, uint dy, uint d, IntPtr e);
  [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L,T,R,B; }
  public static IntPtr Find(string cls) {
    IntPtr f=IntPtr.Zero;
    EnumWindows((h,l)=>{ var c=new StringBuilder(128); GetClassName(h,c,128);
      if (c.ToString()==cls && IsWindowVisible(h)) { f=h; return false; } return true; }, IntPtr.Zero);
    return f;
  }
  public static void Click(int x, int y) {
    SetCursorPos(x,y); mouse_event(0x0002,0,0,0,IntPtr.Zero); mouse_event(0x0004,0,0,0,IntPtr.Zero);
  }
}
'@
[OfficeOtherUI]::SetProcessDPIAware() | Out-Null
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
Add-Type -AssemblyName System.IO.Compression.FileSystem
function Invoke-SafeRemove([string[]]$paths, [switch]$Recurse) {
  foreach ($p in $paths) { if (Test-Path -LiteralPath $p) { Remove-Item -LiteralPath $p -Force -Recurse:$Recurse } }
}
function Stop-StaleHosts {
  Get-CimInstance Win32_Process -Filter "Name='EXCEL.EXE' OR Name='et.exe' OR Name='wps.exe'" |
    Where-Object { $_.CommandLine -match 'Automation|-Embedding' } |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
}
Stop-StaleHosts
# Guard against Office COM automation hangs (especially Excel Save after OLE edit).
$watchdog = New-Object System.Threading.Timer({ param($s) Stop-StaleHosts; Stop-Process -Id $PID -Force }, $null, 120000, [Threading.Timeout]::Infinite)

function Assert-ZipPart([string]$path, [string]$pattern, [int]$minBytes) {
  $zip = [IO.Compression.ZipFile]::OpenRead($path)
  try {
    $entry = $zip.Entries | Where-Object { $_.FullName -like $pattern } | Select-Object -First 1
    if (-not $entry -or $entry.Length -lt $minBytes) { throw "Missing or empty $pattern in $path" }
    return ,$entry
  } finally { $zip.Dispose() }
}
function Read-ZipBytes([string]$path, [string]$pattern) {
  $zip = [IO.Compression.ZipFile]::OpenRead($path)
  try {
    $entry = $zip.Entries | Where-Object { $_.FullName -like $pattern } | Select-Object -First 1
    if (-not $entry) { throw "Missing $pattern in $path" }
    $ms = New-Object IO.MemoryStream
    $s = $entry.Open(); $s.CopyTo($ms); $s.Close()
    return ,$ms.ToArray()
  } finally { $zip.Dispose() }
}

# 1) Microsoft Excel: insert, resize, activate, edit (delete shapes), save back.
$excelOut = Join-Path $root 'out\test-excel-ole.xlsx'
Invoke-SafeRemove @($excelOut)
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $true
$excel.DisplayAlerts = $false
try {
  $wb = $excel.Workbooks.Add()
  $ws = $wb.Worksheets.Item(1)
  $ole = $ws.OLEObjects().Add('DrawioOle.Document', [Type]::Missing, $false, $false, 20, 20, 400, 240)
  if ($ole.progID -ne 'DrawioOle.Document') { throw "Unexpected Excel OLE ProgID: $($ole.progID)" }
  $ole.Width = 600
  if ([math]::Abs($ole.Width - 600) -gt 1) { throw 'Excel OLE object did not resize' }
  $wb.SaveAs($excelOut, 51)
  $ole.Activate()
  for ($i=0; $i -lt 60 -and [OfficeOtherUI]::Find('DrawioOleEditor') -eq [IntPtr]::Zero; $i++) { Start-Sleep -Milliseconds 250 }
  $h = [OfficeOtherUI]::Find('DrawioOleEditor')
  if ($h -eq [IntPtr]::Zero) { throw 'Excel OLE editor not found' }
  $r = New-Object OfficeOtherUI+RECT
  [OfficeOtherUI]::GetWindowRect($h, [ref]$r) | Out-Null
  Start-Sleep -Seconds 5
  [OfficeOtherUI]::SwitchToThisWindow($h, $true)
  [OfficeOtherUI]::SetForegroundWindow($h) | Out-Null
  Start-Sleep -Milliseconds 500
  [OfficeOtherUI]::Click([int](($r.L+$r.R)/2), [int](($r.T+$r.B)/2))
  Start-Sleep -Milliseconds 400
  [System.Windows.Forms.SendKeys]::SendWait('^a')
  Start-Sleep -Milliseconds 400
  [System.Windows.Forms.SendKeys]::SendWait('{DEL}')
  Start-Sleep -Seconds 2
  [System.Windows.Forms.SendKeys]::SendWait('^s')
  for ($i=0; $i -lt 40 -and [OfficeOtherUI]::Find('DrawioOleEditor') -ne [IntPtr]::Zero; $i++) { Start-Sleep -Milliseconds 250 }
  if ([OfficeOtherUI]::Find('DrawioOleEditor') -ne [IntPtr]::Zero) { throw 'Excel OLE editor did not close on Save & Exit' }
  Start-Sleep -Seconds 2
  $wb.Save()
  try { $wb.Close($false) } catch { }
} finally { try { $excel.Quit() } catch { } }
$bin = [Text.Encoding]::UTF8.GetString((Read-ZipBytes $excelOut 'xl/embeddings/oleObject*.bin'))
$emf = Assert-ZipPart $excelOut 'xl/media/*.emf' 100
if ($bin -like '*Hello draw.io OLE*') { throw 'Excel edit did not propagate to embedded XML' }
Write-Host "OK Excel insert/resize/edit/save-back (EMF $($emf.Length) B)"

# 2) WPS Spreadsheets (KET.Application): insert and save.
$ketOut = Join-Path $root 'out\test-wps-et.xlsx'
Invoke-SafeRemove @($ketOut)
$et = New-Object -ComObject KET.Application
$et.Visible = $true
try {
  $wb = $et.Workbooks.Add()
  $ws = $wb.Worksheets.Item(1)
  $ole = $ws.OLEObjects().Add('DrawioOle.Document', [Type]::Missing, $false, $false, 20, 20, 400, 240)
  if ($ole.progID -ne 'DrawioOle.Document') { throw "Unexpected WPS Spreadsheets ProgID: $($ole.progID)" }
  $wb.SaveAs($ketOut, 51)
  try { $wb.Close($false) } catch { }
} finally { try { $et.Quit() } catch { } }
$bin = Read-ZipBytes $ketOut 'xl/embeddings/oleObject*.bin'
$emf = Assert-ZipPart $ketOut 'xl/media/*.emf' 100
Write-Host "OK WPS Spreadsheets insert/save (EMF $($emf.Length) B, bin $($bin.Length) B)"

# 3) WPS Writer (KWPS.Application): insert, resize and save.
$wpsOut = Join-Path $root 'out\test-wps-writer.docx'
Invoke-SafeRemove @($wpsOut)
$wps = New-Object -ComObject KWPS.Application
$wps.Visible = $true
try {
  $doc = $wps.Documents.Add()
  $shape = $doc.InlineShapes.AddOLEObject('DrawioOle.Document')
  $shape.LockAspectRatio = 0
  $shape.Width = 400
  $shape.Height = 240
  if ([math]::Abs($shape.Width - 400) -gt 1) { throw 'WPS Writer OLE object did not resize' }
  $doc.SaveAs2($wpsOut, 16)
  try { $doc.Close() } catch { }
} finally { try { $wps.Quit() } catch { } }
$bin = Read-ZipBytes $wpsOut 'word/embeddings/oleObject*.bin'
$emf = Assert-ZipPart $wpsOut 'word/media/*.emf' 100
Write-Host "OK WPS Writer insert/resize/save (EMF $($emf.Length) B, bin $($bin.Length) B)"
$watchdog.Dispose()
