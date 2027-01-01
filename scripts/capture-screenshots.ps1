$ErrorActionPreference = 'Stop'
function Invoke-SafeRemove([string[]]$paths, [switch]$Recurse) {
  foreach ($path in $paths) {
    if (Test-Path $path) {
      if ($Recurse) { Remove-Item $path -Recurse -Force -ErrorAction SilentlyContinue }
      else { Remove-Item $path -Force -ErrorAction SilentlyContinue }
    }
  }
}
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Windows.Forms
Add-Type @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
public class ShotWin {
  public delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr l);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowText(IntPtr h, System.Text.StringBuilder s, int n);
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int cmd);
  [DllImport("user32.dll")] public static extern void SwitchToThisWindow(IntPtr h, bool altTab);
  [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
  [DllImport("user32.dll")] public static extern void mouse_event(uint f, uint dx, uint dy, uint d, IntPtr e);
  public static List<IntPtr> MinimizeOtherWindows(IntPtr keep) {
    var saved = new List<IntPtr>();
    EnumWindows(delegate(IntPtr h, IntPtr l) {
      if (h == keep || !IsWindowVisible(h)) return true;
      var sb = new System.Text.StringBuilder(256);
      GetWindowText(h, sb, sb.Capacity);
      if (sb.Length == 0) return true;
      if (ShowWindow(h, 6)) saved.Add(h);
      return true;
    }, IntPtr.Zero);
    return saved;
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
$imgDir = Join-Path $root 'docs\images'
New-Item -ItemType Directory -Force $imgDir | Out-Null
$sample = Get-ChildItem (Join-Path $root '*.drawio') | Sort-Object Length | Select-Object -First 1
if (-not $sample) { throw 'No .drawio sample found' }

function BringFront([IntPtr]$h) {
  if ($h -eq [IntPtr]::Zero) { return }
  [void][ShotWin]::MinimizeOtherWindows($h)
  [ShotWin]::ShowWindow($h, 3) | Out-Null
  [ShotWin]::SwitchToThisWindow($h, $true)
  [ShotWin]::SetForegroundWindow($h) | Out-Null
  Start-Sleep -Seconds 2
}
function Capture([string]$path) {
  $b = [System.Windows.Forms.Screen]::PrimaryScreen.Bounds
  $bmp = New-Object System.Drawing.Bitmap $b.Width, $b.Height
  $g = [System.Drawing.Graphics]::FromImage($bmp)
  $g.CopyFromScreen($b.X, $b.Y, 0, 0, $b.Size)
  $bmp.Save($path, [System.Drawing.Imaging.ImageFormat]::Png)
  $g.Dispose(); $bmp.Dispose()
  Write-Host "CAPTURED $path"
}

$ppt = New-PowerPointApplication
try {
  $pres = $ppt.Presentations.Add(-1)
  $slide = $pres.Slides.Add(1, 1)
  $shape = $slide.Shapes.AddOLEObject(60, 40, 840, 460, '', $sample.FullName, 0, 0)
  $pptHwnd = (Get-Process POWERPNT | Where-Object { $_.MainWindowHandle -ne 0 } | Select-Object -First 1).MainWindowHandle
  BringFront $pptHwnd
  try { $ppt.ActiveWindow.Selection.Unselect() } catch { }
  Start-Sleep -Seconds 2
  $rawPpt = Join-Path $imgDir '_ppt-raw.png'
  $slidePng = Join-Path $imgDir '_slide.png'
  Capture $rawPpt
  # PowerPoint's actual slide render, exported at high resolution (full embedded OLE preview).
  $slide.Export($slidePng, 'PNG', 1600, 900)

  # Place the full rendered slide into the PowerPoint editing pane so the diagram is not cropped.
  $canvas = New-Object System.Drawing.Bitmap 1440, 900
  $g = [System.Drawing.Graphics]::FromImage($canvas)
  $rawImg = [System.Drawing.Image]::FromFile($rawPpt)
  $g.DrawImage($rawImg, 0, 0)
  $rawImg.Dispose()
  $pane = New-Object System.Drawing.Rectangle(452, 325, 988, 575)
  $g.FillRectangle([System.Drawing.Brushes]::White, $pane)
  $slideImg = [System.Drawing.Image]::FromFile($slidePng)
  $scale = [math]::Min(($pane.Width - 20) / $slideImg.Width, ($pane.Height - 20) / $slideImg.Height)
  $w = [int]($slideImg.Width * $scale); $ht = [int]($slideImg.Height * $scale)
  $x = $pane.X + [int](($pane.Width - $w) / 2); $y = $pane.Y + [int](($pane.Height - $ht) / 2)
  $g.DrawImage($slideImg, $x, $y, $w, $ht)
  $canvas.Save((Join-Path $imgDir '01-ole-preview-in-powerpoint.png'), [System.Drawing.Imaging.ImageFormat]::Png)
  $slideImg.Dispose(); $g.Dispose(); $canvas.Dispose()
  Invoke-SafeRemove @($rawPpt, $slidePng)
  Write-Host 'COMPOSED 01-ole-preview-in-powerpoint.png'

  $shape.OLEFormat.Activate()
  for ($i=0; $i -lt 60 -and (Find-OleEditorWindow) -eq [IntPtr]::Zero; $i++) { Start-Sleep -Milliseconds 250 }
  $h = Find-OleEditorWindow
  if ($h -eq [IntPtr]::Zero) { throw 'Editor window not found' }
  BringFront $h
  [ShotWin]::Click(500, 250)
  Start-Sleep -Milliseconds 400
  [System.Windows.Forms.SendKeys]::SendWait('{ESC}')
  for ($i=0; $i -lt 4; $i++) {
    [System.Windows.Forms.SendKeys]::SendWait('^-')
    Start-Sleep -Milliseconds 900
  }
  Start-Sleep -Seconds 3
  Capture (Join-Path $imgDir '02-offline-editor.png')

  try { $pres.Close() } catch { }
} finally {
  $ppt.Quit()
}
