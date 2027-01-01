$ErrorActionPreference = 'Stop'
function Invoke-SafeRemove([string[]]$paths, [switch]$Recurse) {
  foreach ($path in $paths) {
    if (Test-Path $path) {
      if ($Recurse) { Remove-Item $path -Recurse -Force -ErrorAction SilentlyContinue }
      else { Remove-Item $path -Force -ErrorAction SilentlyContinue }
    }
  }
}
Add-Type @'
using System; using System.Runtime.InteropServices;
public class ContentFitDpi {
  [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
  [DllImport("user32.dll")] public static extern IntPtr GetDC(IntPtr h);
  [DllImport("gdi32.dll")] public static extern int GetDeviceCaps(IntPtr h, int i);
  [DllImport("user32.dll")] public static extern int ReleaseDC(IntPtr h, IntPtr dc);
  [DllImport("user32.dll")] public static extern bool MoveWindow(IntPtr h, int x, int y, int w, int ht, bool r);
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern bool IsWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
  [DllImport("user32.dll")] public static extern void mouse_event(uint f, uint dx, uint dy, uint d, IntPtr e);
  public static int Dpi() {
    IntPtr dc = GetDC(IntPtr.Zero);
    int d = GetDeviceCaps(dc, 88 /*LOGPIXELSX*/);
    ReleaseDC(IntPtr.Zero, dc);
    return d;
  }
  public static void Click(int x, int y) {
    SetCursorPos(x,y); mouse_event(0x0002,0,0,0,IntPtr.Zero); mouse_event(0x0004,0,0,0,IntPtr.Zero);
  }
}
'@
[ContentFitDpi]::SetProcessDPIAware() | Out-Null
Add-Type -AssemblyName System.Drawing
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
. (Join-Path $root 'scripts\_test-run.ps1')
$dpi = [ContentFitDpi]::Dpi()
$scale = $dpi / 192.0
Write-Host "System DPI=$dpi (100% scaling = 96)"
$file = Get-ChildItem (Join-Path $root '*.drawio') | Where-Object { $_.Length -gt 25000 } | Select-Object -First 1
if (-not $file) { throw 'Train diagram not found' }
$target = Join-Path $root 'out\content-fit.pptx'
Invoke-SafeRemove @($target)

$ppt = New-PowerPointApplication
try {
  $pres = $ppt.Presentations.Add(-1)
  $slide = $pres.Slides.Add(1, 1)
  $shape = $slide.Shapes.AddOLEObject(40, 40, 900, 520, '', $file.FullName, 0, 0)
  Start-Sleep -Seconds 2
  $shape.OLEFormat.Activate()
  for ($i=0; $i -lt 60 -and (Find-OleEditorWindow) -eq [IntPtr]::Zero; $i++) { Start-Sleep -Milliseconds 250 }
  $h = Find-OleEditorWindow()
  if ($h -eq [IntPtr]::Zero) { throw 'Editor not found' }
  [ContentFitDpi]::MoveWindow($h, 0, 0, [int](1400*$scale), [int](880*$scale), $true) | Out-Null
  [ContentFitDpi]::SetForegroundWindow($h) | Out-Null
  Start-Sleep -Seconds 4
  [ContentFitDpi]::Click([int](365*$scale), [int](625*$scale))
  Start-Sleep -Seconds 1
  [ContentFitDpi]::Click([int](120*$scale), [int](95*$scale))
  Start-Sleep -Milliseconds 600
  [ContentFitDpi]::Click([int](220*$scale), [int](560*$scale))
  for ($i=0; $i -lt 80 -and [ContentFitDpi]::IsWindow($h); $i++) { Start-Sleep -Milliseconds 250 }
  Start-Sleep -Seconds 2
  $pres.SaveAs($target, 24)
  $emf = Get-ZipEntryBytes $target 'ppt/media/image*.emf'
  $tmp = Join-Path $env:TEMP 'content-fit.emf'
  [IO.File]::WriteAllBytes($tmp, $emf)
  $mf = New-Object System.Drawing.Imaging.Metafile $tmp
  Write-Host "OLE shape=$([math]::Round($shape.Width,1))x$([math]::Round($shape.Height,1)) pt; EMF=$($mf.Width)x$($mf.Height) px; EMF bytes=$($emf.Length)"
  $mf.Dispose()
  try { $pres.Close() } catch { }
} finally { $ppt.Quit() }
