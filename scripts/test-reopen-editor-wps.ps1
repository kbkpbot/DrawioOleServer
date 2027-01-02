$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
. (Join-Path $root 'scripts\_test-run.ps1')
. (Join-Path $root 'scripts\_sample.ps1')
Add-Type @'
using System; using System.Text; using System.Runtime.InteropServices;
public class ReopenWPSW {
  public delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr l);
  [DllImport("user32.dll")] public static extern int GetClassName(IntPtr h, StringBuilder sb, int n);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
  [DllImport("user32.dll")] public static extern bool IsWindow(IntPtr h);
  public static IntPtr Find() {
    IntPtr f = IntPtr.Zero;
    EnumWindows((h,l)=>{ var c=new StringBuilder(128); GetClassName(h,c,128);
      if (c.ToString()=="DrawioOleEditor" && IsWindowVisible(h)) { f=h; return false; } return true; }, IntPtr.Zero);
    return f;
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
  Write-Host "1st Activate..."
  $shape.OLEFormat.Activate()
  Start-Sleep -Seconds 4
  $h1 = [ReopenWPSW]::Find()
  Write-Host "1st HWND=$h1"
  if ($h1 -eq [IntPtr]::Zero) { throw 'First editor did not open' }
  [ReopenWPSW]::PostMessage($h1, 0x0112, [IntPtr]0xF060, [IntPtr]::Zero) | Out-Null
  for ($i=0; $i -lt 50 -and [ReopenWPSW]::IsWindow($h1); $i++) { Start-Sleep -Milliseconds 200 }
  Write-Host "After X IsWindow=$([ReopenWPSW]::IsWindow($h1))"

  Write-Host "2nd Activate..."
  $activateErr = ''
  try { $shape.OLEFormat.Activate(); Write-Host '2nd Activate returned' }
  catch { $activateErr = $_.Exception.Message; Write-Host "2nd Activate ERR: $activateErr" }
  Start-Sleep -Seconds 5
  $h2 = [ReopenWPSW]::Find()
  Write-Host "2nd HWND=$h2"
  if ($h2 -eq [IntPtr]::Zero) { throw "Second editor did not open ($activateErr)" }
  try { $pres.Close() } catch { }
} finally {
  try { $wpp.Quit() } catch { }
  Stop-OleTestHosts
}
