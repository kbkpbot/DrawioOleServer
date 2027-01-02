$ErrorActionPreference = 'Stop'
Add-Type @'
using System; using System.Text; using System.Runtime.InteropServices;
public class ReopenW {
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
. (Join-Path $PSScriptRoot '_test-run.ps1')
$ppt = New-PowerPointApplication
try {
  $pres = $ppt.Presentations.Add(-1)
  $slide = $pres.Slides.Add(1, 1)
  $shape = $slide.Shapes.AddOLEObject(80, 80, 600, 360, 'DrawioOle.Document', '', 0, 0)
  Start-Sleep -Seconds 2
  Write-Host "1st Activate..."
  $ole = $shape.OLEFormat
  if ($ole -eq $null) { $ole = $slide.Shapes.Item(1).OLEFormat }
  $ole.Activate()
  Start-Sleep -Seconds 4
  $h1 = [ReopenW]::Find()
  Write-Host "1st HWND=$h1 pid(s)=$((Get-Process DrawioOleServer -ErrorAction SilentlyContinue | ForEach-Object Id) -join ',')"
  if ($h1 -eq [IntPtr]::Zero) { throw 'First editor did not open' }
  [ReopenW]::PostMessage($h1, 0x0112, [IntPtr]0xF060, [IntPtr]::Zero) | Out-Null
  for ($i=0; $i -lt 50 -and [ReopenW]::IsWindow($h1); $i++) { Start-Sleep -Milliseconds 200 }
  Write-Host "After X close IsWindow=$([ReopenW]::IsWindow($h1)) pid(s)=$((Get-Process DrawioOleServer -ErrorAction SilentlyContinue | ForEach-Object Id) -join ',')"

  Write-Host "2nd Activate..."
  $activateErr = ''
  try { $shape.OLEFormat.Activate(); Write-Host '2nd Activate returned' }
  catch { $activateErr = $_.Exception.Message; Write-Host "2nd Activate ERR: $activateErr" }
  Start-Sleep -Seconds 5
  $h2 = [ReopenW]::Find()
  Write-Host "2nd HWND=$h2 pid(s)=$((Get-Process DrawioOleServer -ErrorAction SilentlyContinue | ForEach-Object Id) -join ',')"
  if ($h2 -eq [IntPtr]::Zero) { throw "Second editor did not open ($activateErr)" }
  try { $pres.Close() } catch { }
} finally {
  try { $ppt.Quit() } catch { }
  Stop-OleTestHosts
}
