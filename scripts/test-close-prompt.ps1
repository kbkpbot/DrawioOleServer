$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms, System.Drawing, System.IO.Compression.FileSystem
Add-Type @'
using System; using System.Text; using System.Runtime.InteropServices;
public class ClosePromptUI {
  public delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr l);
  [DllImport("user32.dll")] public static extern int GetClassName(IntPtr h, StringBuilder sb, int n);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowText(IntPtr h, StringBuilder sb, int n);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern void SwitchToThisWindow(IntPtr h, bool altTab);
  [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
  [DllImport("user32.dll")] public static extern void mouse_event(uint f, uint dx, uint dy, uint d, IntPtr e);
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  public struct RECT { public int Left, Top, Right, Bottom; }
  public static IntPtr FindByTitle(string title) {
    IntPtr f = IntPtr.Zero;
    EnumWindows((h,l)=>{ var sb=new StringBuilder(256); GetWindowText(h,sb,256);
      if (IsWindowVisible(h) && sb.ToString()==title) { f=h; return false; } return true; }, IntPtr.Zero);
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

function Wait-Dialog {
  for ($i=0; $i -lt 40; $i++) {
    $d = [ClosePromptUI]::FindByTitle('Draw.io Diagram')
    if ($d -ne [IntPtr]::Zero) { return $d }
    Start-Sleep -Milliseconds 200
  }
  throw 'Save-changes dialog did not appear after clicking X on a modified diagram'
}

function Answer-Dialog([IntPtr]$d, [string]$keys) {
  [ClosePromptUI]::SetForegroundWindow($d) | Out-Null
  Start-Sleep -Milliseconds 200
  [System.Windows.Forms.SendKeys]::SendWait($keys)
}

# Case 1: modified + X + Yes -> edits saved and propagated.
$before = Join-Path $root 'out\prompt-yes-before.pptx'
$after = Join-Path $root 'out\prompt-yes-after.pptx'
Remove-Item $before, $after -ErrorAction SilentlyContinue
$ppt = New-PowerPointApplication
try {
  $pres = $ppt.Presentations.Add(-1)
  $slide = $pres.Slides.Add(1, 1)
  $shape = $slide.Shapes.AddOLEObject(80, 80, 900, 600, 'DrawioOle.Document', '', 0, 0)
  Start-Sleep -Seconds 2
  $pres.SaveAs($before, 24)
  $shape.OLEFormat.Activate()
  for ($i=0; $i -lt 60 -and (Find-OleEditorWindow) -eq [IntPtr]::Zero; $i++) { Start-Sleep -Milliseconds 250 }
  $h = Find-OleEditorWindow
  if ($h -eq [IntPtr]::Zero) { throw 'Editor window not found' }
  [ClosePromptUI]::SwitchToThisWindow($h, $true)
  [ClosePromptUI]::SetForegroundWindow($h) | Out-Null
  Start-Sleep -Seconds 5
  $r = New-Object ClosePromptUI+RECT
  [ClosePromptUI]::GetWindowRect($h, [ref]$r) | Out-Null
  [ClosePromptUI]::Click([int](($r.Left+$r.Right)/2)+150, [int](($r.Top+$r.Bottom)/2)-50)
  Start-Sleep -Milliseconds 400
  [System.Windows.Forms.SendKeys]::SendWait('^a')
  Start-Sleep -Milliseconds 400
  [System.Windows.Forms.SendKeys]::SendWait('{DEL}')
  Start-Sleep -Milliseconds 1200
  [ClosePromptUI]::Click($r.Right - 18, $r.Top + 16)
  Answer-Dialog (Wait-Dialog) '{ENTER}'
  for ($i=0; $i -lt 40 -and [ClosePromptUI]::FindByTitle('Draw.io Diagram') -ne [IntPtr]::Zero; $i++) { Start-Sleep -Milliseconds 250 }
  for ($i=0; $i -lt 40 -and (Find-OleEditorWindow) -ne [IntPtr]::Zero; $i++) { Start-Sleep -Milliseconds 250 }
  if ((Find-OleEditorWindow) -ne [IntPtr]::Zero) { throw 'Editor did not close after Yes' }
  $pres.SaveAs($after, 24)
  try { $pres.Close() } catch { }
} finally { $ppt.Quit() }
$binYes = [Text.Encoding]::UTF8.GetString((Get-ZipEntryBytes $after 'ppt/embeddings/oleObject*.bin'))
if ($binYes -like '*Hello draw.io OLE*') { throw 'Yes did not save the modified diagram' }
Write-Host 'OK modified + X + Yes saves changes'

# Case 2: modified + X + No -> edits discarded.
$before = Join-Path $root 'out\prompt-no-before.pptx'
$after = Join-Path $root 'out\prompt-no-after.pptx'
Remove-Item $before, $after -ErrorAction SilentlyContinue
$ppt = New-PowerPointApplication
try {
  $pres = $ppt.Presentations.Add(-1)
  $slide = $pres.Slides.Add(1, 1)
  $shape = $slide.Shapes.AddOLEObject(80, 80, 900, 600, 'DrawioOle.Document', '', 0, 0)
  Start-Sleep -Seconds 2
  $pres.SaveAs($before, 24)
  $shape.OLEFormat.Activate()
  for ($i=0; $i -lt 60 -and (Find-OleEditorWindow) -eq [IntPtr]::Zero; $i++) { Start-Sleep -Milliseconds 250 }
  $h = Find-OleEditorWindow
  if ($h -eq [IntPtr]::Zero) { throw 'Editor window not found' }
  [ClosePromptUI]::SwitchToThisWindow($h, $true)
  [ClosePromptUI]::SetForegroundWindow($h) | Out-Null
  Start-Sleep -Seconds 5
  $r = New-Object ClosePromptUI+RECT
  [ClosePromptUI]::GetWindowRect($h, [ref]$r) | Out-Null
  [ClosePromptUI]::Click([int](($r.Left+$r.Right)/2)+150, [int](($r.Top+$r.Bottom)/2)-50)
  Start-Sleep -Milliseconds 400
  [System.Windows.Forms.SendKeys]::SendWait('^a')
  Start-Sleep -Milliseconds 400
  [System.Windows.Forms.SendKeys]::SendWait('{DEL}')
  Start-Sleep -Milliseconds 1200
  [ClosePromptUI]::Click($r.Right - 18, $r.Top + 16)
  Answer-Dialog (Wait-Dialog) '%n'
  for ($i=0; $i -lt 40 -and (Find-OleEditorWindow) -ne [IntPtr]::Zero; $i++) { Start-Sleep -Milliseconds 250 }
  if ((Find-OleEditorWindow) -ne [IntPtr]::Zero) { throw 'Editor did not close after No' }
  $pres.SaveAs($after, 24)
  try { $pres.Close() } catch { }
} finally { $ppt.Quit() }
$binNo = [Text.Encoding]::UTF8.GetString((Get-ZipEntryBytes $after 'ppt/embeddings/oleObject*.bin'))
if ($binNo -notlike '*Hello draw.io OLE*') { throw 'No discarded too much: original diagram missing' }
Write-Host 'OK modified + X + No discards changes'

# Case 3: modified + X + Cancel -> editor stays open; close cleanly via No afterwards.
$ppt = New-PowerPointApplication
try {
  $pres = $ppt.Presentations.Add(-1)
  $slide = $pres.Slides.Add(1, 1)
  $shape = $slide.Shapes.AddOLEObject(80, 80, 900, 600, 'DrawioOle.Document', '', 0, 0)
  Start-Sleep -Seconds 2
  $shape.OLEFormat.Activate()
  for ($i=0; $i -lt 60 -and (Find-OleEditorWindow) -eq [IntPtr]::Zero; $i++) { Start-Sleep -Milliseconds 250 }
  $h = Find-OleEditorWindow
  if ($h -eq [IntPtr]::Zero) { throw 'Editor window not found' }
  [ClosePromptUI]::SwitchToThisWindow($h, $true)
  [ClosePromptUI]::SetForegroundWindow($h) | Out-Null
  Start-Sleep -Seconds 5
  $r = New-Object ClosePromptUI+RECT
  [ClosePromptUI]::GetWindowRect($h, [ref]$r) | Out-Null
  [ClosePromptUI]::Click([int](($r.Left+$r.Right)/2)+150, [int](($r.Top+$r.Bottom)/2)-50)
  Start-Sleep -Milliseconds 400
  [System.Windows.Forms.SendKeys]::SendWait('^a')
  Start-Sleep -Milliseconds 400
  [System.Windows.Forms.SendKeys]::SendWait('{DEL}')
  Start-Sleep -Milliseconds 1200
  [ClosePromptUI]::Click($r.Right - 18, $r.Top + 16)
  Answer-Dialog (Wait-Dialog) '{ESC}'
  Start-Sleep -Seconds 1
  if ((Find-OleEditorWindow) -eq [IntPtr]::Zero) { throw 'Cancel closed the editor' }
  [ClosePromptUI]::SetForegroundWindow($h) | Out-Null
  [ClosePromptUI]::Click($r.Right - 18, $r.Top + 16)
  Answer-Dialog (Wait-Dialog) '%n'
  for ($i=0; $i -lt 40 -and (Find-OleEditorWindow) -ne [IntPtr]::Zero; $i++) { Start-Sleep -Milliseconds 250 }
  if ((Find-OleEditorWindow) -ne [IntPtr]::Zero) { throw 'Editor did not close after second X + No' }
  try { $pres.Close() } catch { }
} finally { $ppt.Quit() }
Write-Host 'OK modified + X + Cancel keeps editor open'
