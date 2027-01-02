$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
. (Join-Path $root 'scripts\_test-run.ps1')
. (Join-Path $root 'scripts\_sample.ps1')
Add-Type @'
using System; using System.Text; using System.Runtime.InteropServices;
public class WinCloseW {
  public delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr l);
  [DllImport("user32.dll")] public static extern int GetClassName(IntPtr h, StringBuilder sb, int n);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
  [DllImport("user32.dll")] public static extern bool IsWindow(IntPtr h);
  public static IntPtr FindEditor() {
    IntPtr found = IntPtr.Zero;
    EnumWindows((h,l) => { var c=new StringBuilder(128); GetClassName(h,c,128);
      if (c.ToString()=="DrawioOleEditor" && IsWindowVisible(h)) { found=h; return false; } return true; }, IntPtr.Zero);
    return found;
  }
}
'@
$f = Get-SampleDiagram $root
$wpp = New-Object -ComObject KWPP.Application
$wpp.Visible = -1
$hwnd = [IntPtr]::Zero
try {
  $pres = $wpp.Presentations.Add()
  $slide = $pres.Slides.Add(1, 12)
  $shape = $slide.Shapes.AddOLEObject(40, 40, 900, 520, '', $f, 0, 0)
  Start-Sleep -Seconds 2
  Write-Host "WPS ProgID=$($shape.OLEFormat.ProgID)"
  $shape.OLEFormat.Activate()
  Start-Sleep -Seconds 4
  $hwnd = [WinCloseW]::FindEditor()
  Write-Host "WPS Editor HWND=$hwnd"
  if ($hwnd -eq [IntPtr]::Zero) { throw 'Editor not found' }
  [WinCloseW]::PostMessage($hwnd, 0x0112, [IntPtr]0xF060, [IntPtr]::Zero) | Out-Null
  for ($i = 0; $i -lt 50 -and [WinCloseW]::IsWindow($hwnd); $i++) { Start-Sleep -Milliseconds 200 }
  Write-Host "After SC_CLOSE IsWindow=$([WinCloseW]::IsWindow($hwnd))"
  if ([WinCloseW]::IsWindow($hwnd)) { throw 'WPS editor window did not close on SC_CLOSE' }
  try { $pres.Close() } catch { }
} finally {
  try { $wpp.Quit() } catch { }
  Stop-OleTestHosts
}
