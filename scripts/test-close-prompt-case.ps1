param([ValidateSet('Yes','No','Cancel')][string]$Case)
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
public class ClosePromptUI {
  public delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr l);
  [DllImport("user32.dll")] public static extern int GetClassName(IntPtr h, StringBuilder sb, int n);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowText(IntPtr h, StringBuilder sb, int n);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int nCmdShow);
  [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int cx, int cy, uint flags);

  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern void SwitchToThisWindow(IntPtr h, bool altTab);
  [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
  [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
  [DllImport("user32.dll")] public static extern void mouse_event(uint f, uint dx, uint dy, uint d, IntPtr e);
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr p, EnumProc cb, IntPtr l);
  [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
  public static void ClickButton(IntPtr dlg, int index) {
    var btns = new System.Collections.Generic.List<RECT>();
    EnumChildWindows(dlg, (h,l) => {
      var c = new StringBuilder(128); GetClassName(h, c, 128);
      if (c.ToString() == "Button") { RECT r; if (GetWindowRect(h, out r)) btns.Add(r); }
      return true;
    }, IntPtr.Zero);
    btns.Sort(delegate(RECT a, RECT b) { return a.Left.CompareTo(b.Left); });
    if (index < 0 || index >= btns.Count) return;
    RECT t = btns[index];
    int x = (t.Left + t.Right) / 2, y = (t.Top + t.Bottom) / 2;
    SetCursorPos(x, y);
    mouse_event(0x0002, 0, 0, 0, IntPtr.Zero);
    mouse_event(0x0004, 0, 0, 0, IntPtr.Zero);
  }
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
[ClosePromptUI]::SetProcessDPIAware() | Out-Null
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
. (Join-Path $root 'scripts\_test-run.ps1')

function Wait-Dialog([int]$steps = 30) {
  for ($i=0; $i -lt $steps; $i++) {
    $d = [ClosePromptUI]::FindByTitle('Draw.io Diagram')
    if ($d -ne [IntPtr]::Zero) { return $d }
    Start-Sleep -Milliseconds 200
  }
  return [IntPtr]::Zero
}

function Edit-And-ClickX([IntPtr]$h) {
  [ClosePromptUI]::ShowWindow($h, 9) | Out-Null
  # A non-elevated automation process cannot steal focus from an elevated console window
  # (UIPI foreground lock), so raise our own editor window above all others first.
  [ClosePromptUI]::SetWindowPos($h, [IntPtr](-1), 0, 0, 0, 0, 0x0043) | Out-Null
  for ($i=0; $i -lt 25 -and [ClosePromptUI]::GetForegroundWindow() -ne $h; $i++) {
    [ClosePromptUI]::SwitchToThisWindow($h, $true)
    [ClosePromptUI]::SetForegroundWindow($h) | Out-Null
    Start-Sleep -Milliseconds 200
  }
  Start-Sleep -Seconds 1
  $r = New-Object ClosePromptUI+RECT
  [ClosePromptUI]::GetWindowRect($h, [ref]$r) | Out-Null
  $cx = [int](($r.Left+$r.Right)/2)
  $cy = [int](($r.Top+$r.Bottom)/2)
  # Click in the canvas area (below the toolbar, right of the left palette) so Ctrl+A/Del
  # reaches the draw.io graph model even when the editor window is smaller than 900x600.
  [ClosePromptUI]::Click($cx + 100, $cy + 20)
  Start-Sleep -Milliseconds 600
  [System.Windows.Forms.SendKeys]::SendWait('^a')
  Start-Sleep -Milliseconds 400
  [System.Windows.Forms.SendKeys]::SendWait('{DEL}')
  Start-Sleep -Milliseconds 3000
  [ClosePromptUI]::Click($r.Right - 18, $r.Top + 16)
  return $r
}

function Modify-Until-Prompt($shape) {
  # GUI focus/load timing can occasionally swallow Ctrl+A/Del; reopen and retry
  # at the case level until the editor actually reports a modified diagram.
  for ($try=1; $try -le 3; $try++) {
    if ((Find-OleEditorWindow) -eq [IntPtr]::Zero) {
      $shape.OLEFormat.Activate()
      for ($i=0; $i -lt 60 -and (Find-OleEditorWindow) -eq [IntPtr]::Zero; $i++) { Start-Sleep -Milliseconds 250 }
    }
    $h = Find-OleEditorWindow
    if ($h -eq [IntPtr]::Zero) { throw 'Editor window not found' }
    Start-Sleep -Seconds 5
    [void](Edit-And-ClickX $h)
    $d = Wait-Dialog 20
    if ($d -ne [IntPtr]::Zero) { return $d }
  }
  $fg = [ClosePromptUI]::GetForegroundWindow()
  $sb = New-Object System.Text.StringBuilder 256
  [ClosePromptUI]::GetWindowText($fg, $sb, 256) | Out-Null
  $hNow = Find-OleEditorWindow
  $rNow = New-Object ClosePromptUI+RECT
  if ($hNow -ne [IntPtr]::Zero) { [ClosePromptUI]::GetWindowRect($hNow, [ref]$rNow) | Out-Null }
  Write-Host "DIAG fg=$fg title='$($sb.ToString())' editor=$hNow rect=$($rNow.Left),$($rNow.Top),$($rNow.Right),$($rNow.Bottom)"
  if ($sb.ToString() -match 'Administrator|PowerShell') {
    throw 'GUI automation foreground lost (possibly an elevated PowerShell console / UIPI): minimize it or run acceptance in an elevated shell'
  }
  throw 'Save-changes dialog did not appear after modifying diagram and clicking X'
}

function Answer-Dialog([IntPtr]$d, [int]$buttonIndex) {
  [ClosePromptUI]::SetForegroundWindow($d) | Out-Null
  Start-Sleep -Milliseconds 200
  [ClosePromptUI]::ClickButton($d, $buttonIndex)
}

function Save-Pres($ppt, $pres, [string]$path) {
  try { $pres.SaveAs($path, 24); return }
  catch {
    # Re-acquire the presentation after OLE activation may invalidate the COM wrapper.
    Start-Sleep -Seconds 1
    $fresh = $ppt.Presentations.Item(1)
    $fresh.SaveAs($path, 24)
  }
}

if ($Case -eq 'Yes') {
# Case 1: modified + X + Yes -> edits saved and propagated.
$before = Join-Path $root 'out\prompt-yes-before.pptx'
$after = Join-Path $root 'out\prompt-yes-after.pptx'
Invoke-SafeRemove @($before, $after)
$ppt = New-PowerPointApplication
try {
  $pres = $ppt.Presentations.Add(-1)
  $slide = $pres.Slides.Add(1, 1)
  $shape = $slide.Shapes.AddOLEObject(80, 80, 900, 600, 'DrawioOle.Document', '', 0, 0)
  Start-Sleep -Seconds 2
  $pres.SaveAs($before, 24)
  $shape.OLEFormat.Activate()
  $d = Modify-Until-Prompt $shape
  Answer-Dialog $d 0
  for ($i=0; $i -lt 40 -and [ClosePromptUI]::FindByTitle('Draw.io Diagram') -ne [IntPtr]::Zero; $i++) { Start-Sleep -Milliseconds 250 }
  for ($i=0; $i -lt 40 -and (Find-OleEditorWindow) -ne [IntPtr]::Zero; $i++) { Start-Sleep -Milliseconds 250 }
  if ((Find-OleEditorWindow) -ne [IntPtr]::Zero) { throw 'Editor did not close after Yes' }
  Save-Pres $ppt $pres $after
  try { $pres.Close() } catch { }
} finally { $ppt.Quit() }
$binYes = [Text.Encoding]::UTF8.GetString((Get-ZipEntryBytes $after 'ppt/embeddings/oleObject*.bin'))
if ($binYes -like '*Hello draw.io OLE*') { throw 'Yes did not save the modified diagram' }
Write-Host 'OK modified + X + Yes saves changes'

}
if ($Case -eq 'No') {
# Case 2: modified + X + No -> edits discarded.
$before = Join-Path $root 'out\prompt-no-before.pptx'
$after = Join-Path $root 'out\prompt-no-after.pptx'
Invoke-SafeRemove @($before, $after)
$ppt = New-PowerPointApplication
try {
  $pres = $ppt.Presentations.Add(-1)
  $slide = $pres.Slides.Add(1, 1)
  $shape = $slide.Shapes.AddOLEObject(80, 80, 900, 600, 'DrawioOle.Document', '', 0, 0)
  Start-Sleep -Seconds 2
  $pres.SaveAs($before, 24)
  $shape.OLEFormat.Activate()
  $d = Modify-Until-Prompt $shape
  Answer-Dialog $d 1
  for ($i=0; $i -lt 40 -and (Find-OleEditorWindow) -ne [IntPtr]::Zero; $i++) { Start-Sleep -Milliseconds 250 }
  if ((Find-OleEditorWindow) -ne [IntPtr]::Zero) { throw 'Editor did not close after No' }
  Save-Pres $ppt $pres $after
  try { $pres.Close() } catch { }
} finally { $ppt.Quit() }
$binNo = [Text.Encoding]::UTF8.GetString((Get-ZipEntryBytes $after 'ppt/embeddings/oleObject*.bin'))
if ($binNo -notlike '*Hello draw.io OLE*') { throw 'No discarded too much: original diagram missing' }
Write-Host 'OK modified + X + No discards changes'

}
if ($Case -eq 'Cancel') {
# Case 3: modified + X + Cancel -> editor stays open; close cleanly via No afterwards.
$ppt = New-PowerPointApplication
try {
  $pres = $ppt.Presentations.Add(-1)
  $slide = $pres.Slides.Add(1, 1)
  $shape = $slide.Shapes.AddOLEObject(80, 80, 900, 600, 'DrawioOle.Document', '', 0, 0)
  Start-Sleep -Seconds 2
  $shape.OLEFormat.Activate()
  $d = Modify-Until-Prompt $shape
  Answer-Dialog $d 2
  Start-Sleep -Seconds 1
  $h = Find-OleEditorWindow
  if ($h -eq [IntPtr]::Zero) { throw 'Cancel closed the editor' }
  $r = New-Object ClosePromptUI+RECT
  [ClosePromptUI]::GetWindowRect($h, [ref]$r) | Out-Null
  [ClosePromptUI]::SetForegroundWindow($h) | Out-Null
  [ClosePromptUI]::Click($r.Right - 18, $r.Top + 16)
  $d2 = Wait-Dialog 30
  if ($d2 -eq [IntPtr]::Zero) { throw 'Save-changes dialog did not appear on second X' }
  Answer-Dialog $d2 1
  for ($i=0; $i -lt 40 -and (Find-OleEditorWindow) -ne [IntPtr]::Zero; $i++) { Start-Sleep -Milliseconds 250 }
  if ((Find-OleEditorWindow) -ne [IntPtr]::Zero) { throw 'Editor did not close after second X + No' }
  try { $pres.Close() } catch { }
} finally { $ppt.Quit() }
Write-Host 'OK modified + X + Cancel keeps editor open'
}
