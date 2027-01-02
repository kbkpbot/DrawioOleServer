$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
. (Join-Path $root 'scripts\_test-run.ps1')
. (Join-Path $root 'scripts\_sample.ps1')
Add-Type @'
using System; using System.Text; using System.Runtime.InteropServices;
public class XClick {
  public delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr l);
  [DllImport("user32.dll")] public static extern int GetClassName(IntPtr h, StringBuilder sb, int n);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
  [DllImport("user32.dll")] public static extern void mouse_event(uint f, uint dx, uint dy, uint d, UIntPtr e);
  [DllImport("user32.dll")] public static extern bool IsWindow(IntPtr h);
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L,T,R,B; }
  public static IntPtr Find() {
    IntPtr f = IntPtr.Zero;
    EnumWindows((h,l)=>{ var c=new StringBuilder(128); GetClassName(h,c,128);
      if (c.ToString()=="DrawioOleEditor" && IsWindowVisible(h)) { f=h; return false; } return true; }, IntPtr.Zero);
    return f;
  }
  public static void ClickX(IntPtr h) {
    SetForegroundWindow(h);
    System.Threading.Thread.Sleep(200);
    RECT r; GetWindowRect(h, out r);
    int x = r.R - 18, y = r.T + 16;
    SetCursorPos(x, y);
    System.Threading.Thread.Sleep(100);
    mouse_event(0x0002,0,0,0,UIntPtr.Zero);
    System.Threading.Thread.Sleep(80);
    mouse_event(0x0004,0,0,0,UIntPtr.Zero);
  }
}
'@
$f = Get-SampleDiagram $root
$wpp = New-Object -ComObject KWPP.Application
$wpp.Visible = -1
try {
  $pres = $wpp.Presentations.Add()
  $slide = $pres.Slides.Add(1, 12)
  $shape = $slide.Shapes.AddOLEObject(80, 80, 600, 360, '', $f, 0, 0)
  Start-Sleep -Seconds 2
  $shape.OLEFormat.Activate()
  Start-Sleep -Seconds 4
  $h1 = [XClick]::Find()
  Write-Host "1st HWND=$h1"
  if ($h1 -eq [IntPtr]::Zero) { throw 'First editor did not open' }
  [XClick]::ClickX($h1)
  for ($i=0; $i -lt 50 -and [XClick]::IsWindow($h1); $i++) { Start-Sleep -Milliseconds 200 }
  if ([XClick]::IsWindow($h1)) { [XClick]::ClickX($h1); Start-Sleep -Seconds 2 }
  Write-Host "After real X click IsWindow=$([XClick]::IsWindow($h1))"
  if ([XClick]::IsWindow($h1)) { throw 'Editor did not close on real X click' }
  Write-Host "2nd Activate..."
  $activateErr = ''
  try { $shape.OLEFormat.Activate() } catch { $activateErr = $_.Exception.Message; Write-Host "ERR $activateErr" }
  Start-Sleep -Seconds 4
  $h2 = [XClick]::Find()
  Write-Host "2nd HWND=$h2"
  if ($h2 -eq [IntPtr]::Zero) { throw "Second editor did not open ($activateErr)" }
  try { $pres.Close() } catch { }
} finally {
  try { $wpp.Quit() } catch { }
  Stop-OleTestHosts
}
