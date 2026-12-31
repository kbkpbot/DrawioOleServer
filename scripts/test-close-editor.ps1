$ErrorActionPreference = 'Stop'
Add-Type @'
using System; using System.Text; using System.Runtime.InteropServices;
public class WinClose {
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
. (Join-Path $PSScriptRoot '_test-run.ps1')
$ppt = New-PowerPointApplication
$hwnd = [IntPtr]::Zero
try {
  $pres = $ppt.Presentations.Add(-1)
  $slide = $pres.Slides.Add(1, 1)
  $shape = $slide.Shapes.AddOLEObject(80, 80, 600, 360, 'DrawioOle.Document', '', 0, 0)
  Start-Sleep -Seconds 2
  $shape.OLEFormat.Activate()
  Start-Sleep -Seconds 4
  $hwnd = [WinClose]::FindEditor()
  Write-Host "Editor HWND=$hwnd"
  if ($hwnd -eq [IntPtr]::Zero) { throw 'Editor window not found' }
  [WinClose]::PostMessage($hwnd, 0x0112, [IntPtr]0xF060, [IntPtr]::Zero) | Out-Null
  Start-Sleep -Seconds 4
  Write-Host "After SC_CLOSE IsWindow=$([WinClose]::IsWindow($hwnd))"
  if ([WinClose]::IsWindow($hwnd)) {
    [WinClose]::PostMessage($hwnd, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero) | Out-Null
    Start-Sleep -Seconds 4
    Write-Host "After WM_CLOSE IsWindow=$([WinClose]::IsWindow($hwnd))"
  }
  if ([WinClose]::IsWindow($hwnd)) { throw 'Editor window did not close on SC_CLOSE/WM_CLOSE' }
  try { $pres.Close() } catch { }
} finally { $ppt.Quit() }
