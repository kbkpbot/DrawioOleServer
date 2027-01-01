$ErrorActionPreference = 'Stop'
function Invoke-SafeRemove([string[]]$paths, [switch]$Recurse) {
  foreach ($path in $paths) {
    if (Test-Path $path) {
      if ($Recurse) { Remove-Item $path -Recurse -Force -ErrorAction SilentlyContinue }
      else { Remove-Item $path -Force -ErrorAction SilentlyContinue }
    }
  }
}
Add-Type -AssemblyName System.Windows.Forms, System.Drawing, System.IO.Compression.FileSystem
Add-Type @'
using System; using System.Text; using System.Runtime.InteropServices;
public class EditPropUI {
  public delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr l);
  [DllImport("user32.dll")] public static extern int GetClassName(IntPtr h, StringBuilder sb, int n);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
  [DllImport("user32.dll")] public static extern void mouse_event(uint f, uint dx, uint dy, uint d, IntPtr e);
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  public struct RECT { public int Left, Top, Right, Bottom; }
  public static IntPtr Find() {
    IntPtr f = IntPtr.Zero;
    EnumWindows((h,l)=>{ var c=new StringBuilder(128); GetClassName(h,c,128);
      if (c.ToString()=="DrawioOleEditor" && IsWindowVisible(h)) { f=h; return false; } return true; }, IntPtr.Zero);
    return f;
  }
  public static void Click(int x, int y) {
    SetCursorPos(x, y);
    mouse_event(0x0002, 0, 0, 0, IntPtr.Zero);
    mouse_event(0x0004, 0, 0, 0, IntPtr.Zero);
  }
}
'@
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
. (Join-Path $root 'scripts\_test-run.ps1')
$before = Join-Path $root 'out\edit-before.pptx'
$after = Join-Path $root 'out\edit-after.pptx'
Invoke-SafeRemove @($before, $after)

function Get-ZipEntryBytes([string]$path, [string]$pattern) {
  $z = [IO.Compression.ZipFile]::OpenRead($path)
  try {
    $e = $z.Entries | Where-Object { $_.FullName -like $pattern } | Select-Object -First 1
    if (-not $e) { throw "Missing $pattern in $path" }
    $ms = New-Object IO.MemoryStream
    $s = $e.Open(); $s.CopyTo($ms); $s.Close()
    return ,$ms.ToArray()
  } finally { $z.Dispose() }
}

$ppt = New-PowerPointApplication
try {
  $pres = $ppt.Presentations.Add(-1)
  $slide = $pres.Slides.Add(1, 1)
  $shape = $slide.Shapes.AddOLEObject(80, 80, 900, 600, 'DrawioOle.Document', '', 0, 0)
  Start-Sleep -Seconds 2
  $pres.SaveAs($before, 24)
  $shape.OLEFormat.Activate()
  for ($i = 0; $i -lt 60 -and [EditPropUI]::Find() -eq [IntPtr]::Zero; $i++) { Start-Sleep -Milliseconds 250 }
  $h = [EditPropUI]::Find()
  if ($h -eq [IntPtr]::Zero) { throw 'Editor window not found' }
  [EditPropUI]::SetForegroundWindow($h) | Out-Null
  Start-Sleep -Seconds 4
  $r = New-Object EditPropUI+RECT
  [EditPropUI]::GetWindowRect($h, [ref]$r) | Out-Null
  # Click on the canvas, select all shapes, delete, then Ctrl+S (embed save action).
  [EditPropUI]::Click([int](($r.Left + $r.Right) / 2) + 150, [int](($r.Top + $r.Bottom) / 2) - 50)
  Start-Sleep -Milliseconds 500
  [System.Windows.Forms.SendKeys]::SendWait('^a')
  Start-Sleep -Milliseconds 500
  [System.Windows.Forms.SendKeys]::SendWait('{DEL}')
  Start-Sleep -Milliseconds 1000
  [System.Windows.Forms.SendKeys]::SendWait('^s')
  Start-Sleep -Seconds 5
  $pres.SaveAs($after, 24)
  try { $pres.Close() } catch { }
} finally { $ppt.Quit() }

$emfBefore = Get-ZipEntryBytes $before 'ppt/media/image*.emf'
$emfAfter = Get-ZipEntryBytes $after 'ppt/media/image*.emf'
$binBefore = [Text.Encoding]::UTF8.GetString((Get-ZipEntryBytes $before 'ppt/embeddings/oleObject*.bin'))
$binAfter = [Text.Encoding]::UTF8.GetString((Get-ZipEntryBytes $after 'ppt/embeddings/oleObject*.bin'))
if ($binBefore -notlike '*Hello draw.io OLE*') { throw 'Baseline OLE XML missing default shape' }
if ($binAfter -like '*Hello draw.io OLE*') { throw 'Deleted shape still present in OLE XML after editor save' }
if ($binAfter -notlike '*<mxGraphModel*') { throw 'Edited OLE XML missing mxGraphModel' }
if ([Linq.Enumerable]::SequenceEqual([byte[]]$emfBefore, [byte[]]$emfAfter)) {
  throw 'EMF preview was not refreshed after editor save'
}
Write-Host "OK editor delete+save propagated to PowerPoint: EMF $($emfBefore.Length) -> $($emfAfter.Length) bytes, OLE XML updated"
