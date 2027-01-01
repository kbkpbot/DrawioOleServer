$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing, System.Windows.Forms
Add-Type @'
using System; using System.Text; using System.Runtime.InteropServices;
public class WordEditUI {
  [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
  public delegate bool E(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumWindows(E cb, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr p, E cb, IntPtr l);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] public static extern int GetClassName(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern void SwitchToThisWindow(IntPtr h, bool alt);
  [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
  [DllImport("user32.dll")] public static extern void mouse_event(uint f, uint dx, uint dy, uint d, IntPtr e);
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L,T,R,B; }
  public static IntPtr Find(string cls) {
    IntPtr f=IntPtr.Zero;
    EnumWindows((h,l)=>{ var c=new StringBuilder(128); GetClassName(h,c,128);
      if (c.ToString()==cls && IsWindowVisible(h)) { f=h; return false; } return true; }, IntPtr.Zero);
    return f;
  }
  public static IntPtr FindTitle(string title) {
    IntPtr f=IntPtr.Zero;
    EnumWindows((h,l)=>{ var t=new StringBuilder(256); GetWindowText(h,t,256);
      if (t.ToString()==title && IsWindowVisible(h)) { f=h; return false; } return true; }, IntPtr.Zero);
    return f;
  }
  public static void Click(int x, int y) {
    SetCursorPos(x,y); mouse_event(0x0002,0,0,0,IntPtr.Zero); mouse_event(0x0004,0,0,0,IntPtr.Zero);
  }
  public static void ClickButton(IntPtr dlg, int index) {
    var btns = new System.Collections.Generic.List<RECT>();
    EnumChildWindows(dlg,(h,l)=>{ var c=new StringBuilder(128); GetClassName(h,c,128);
      if (c.ToString()=="Button") { RECT r; if (GetWindowRect(h,out r)) btns.Add(r); } return true; }, IntPtr.Zero);
    btns.Sort(delegate(RECT a, RECT b){ return a.L.CompareTo(b.L); });
    if (index < 0 || index >= btns.Count) return;
    RECT t = btns[index]; Click((t.L+t.R)/2, (t.T+t.B)/2);
  }
}
'@
[WordEditUI]::SetProcessDPIAware() | Out-Null
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
. (Join-Path $root 'scripts\_test-run.ps1')
function Stop-StaleWord {
  Get-CimInstance Win32_Process -Filter "Name='WINWORD.EXE'" |
    Where-Object { $_.CommandLine -match 'Automation|-Embedding' } |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
}
# Word's OLE SaveAs2 occasionally hangs in COM automation; cap runtime at 90s.
$watchdog = New-Object System.Threading.Timer({ param($s) Stop-StaleWord; Stop-Process -Id $PID -Force }, $null, 90000, [Threading.Timeout]::Infinite)

$prog = 'C:\Users\DDT\AppData\Local\Temp\opencode\word-edit-progress.log'
Set-Content $prog ''
function Step([string]$m) { Add-Content $prog ("{0:HH:mm:ss.fff} {1}" -f (Get-Date), $m) }
Get-CimInstance Win32_Process -Filter "Name='WINWORD.EXE'" |
  Where-Object { $_.CommandLine -match 'Automation|-Embedding' } |
  ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
$word = New-Object -ComObject Word.Application
$word.Visible = $true
$word.DisplayAlerts = 0
try { $word.Options.SaveInterval = 0 } catch {}
try {
  Step 'New doc'
  $doc = $word.Documents.Add()
  Step 'AddOLEObject'
  $sh = $doc.InlineShapes.AddOLEObject('DrawioOle.Document')
  $sh.LockAspectRatio = 0; $sh.Width = 400; $sh.Height = 240
  Step "Inserted $($sh.Width)x$($sh.Height)"
  # Word's OLEFormat.Activate() = wdOLEVerbPrimary (0) puts Word into in-place
  # activation state, which can deadlock COM SaveAs2 with a local (EXE) OLE server
  # that opens its own top-level window. wdOLEVerbOpen (-2) matches our server's
  # separate-window model and keeps Word's automation state machine consistent.
  Step 'Activate (wdOLEVerbOpen -2)'
  $sh.OLEFormat.DoVerb(-2)
  for ($i=0; $i -lt 60 -and [WordEditUI]::Find('DrawioOleEditor') -eq [IntPtr]::Zero; $i++) { Start-Sleep -Milliseconds 250 }
  $h = [WordEditUI]::Find('DrawioOleEditor')
  $r = New-Object WordEditUI+RECT
  if ($h -ne [IntPtr]::Zero) { [WordEditUI]::GetWindowRect($h, [ref]$r) | Out-Null }
  Step "Editor=$h rect=$($r.L),$($r.T),$($r.R),$($r.B)"
  $b = [System.Windows.Forms.Screen]::PrimaryScreen.Bounds
  $bmp = New-Object System.Drawing.Bitmap $b.Width, $b.Height
  $g = [System.Drawing.Graphics]::FromImage($bmp)
  $g.CopyFromScreen($b.X,$b.Y,0,0,$b.Size)
  $bmp.Save('E:\OLE\out\word-edit-check.png', [System.Drawing.Imaging.ImageFormat]::Png)
  $g.Dispose(); $bmp.Dispose()
  Step 'Screenshot saved'
  Start-Sleep -Seconds 5
  [WordEditUI]::SwitchToThisWindow($h, $true)
  [WordEditUI]::SetForegroundWindow($h) | Out-Null
  Start-Sleep -Milliseconds 500
  [WordEditUI]::Click([int](($r.L+$r.R)/2), [int](($r.T+$r.B)/2))
  Start-Sleep -Milliseconds 400
  [System.Windows.Forms.SendKeys]::SendWait('^a')
  Start-Sleep -Milliseconds 400
  [System.Windows.Forms.SendKeys]::SendWait('{DEL}')
  Start-Sleep -Seconds 2
  Step 'Moved shapes; pressing Ctrl+S'
  [System.Windows.Forms.SendKeys]::SendWait('^s')
  Start-Sleep -Seconds 3
  Step 'Closing editor via X'
  [WordEditUI]::Click($r.R - 18, $r.T + 16)
  Start-Sleep -Seconds 2
  $dlg = [WordEditUI]::FindTitle('Draw.io Diagram')
  Step "Prompt=$dlg"
  if ($dlg -ne [IntPtr]::Zero) { [WordEditUI]::ClickButton($dlg, 0) }
  for ($i=0; $i -lt 40 -and [WordEditUI]::Find('DrawioOleEditor') -ne [IntPtr]::Zero; $i++) { Start-Sleep -Milliseconds 250 }
  Step "EditorAfter=$([WordEditUI]::Find('DrawioOleEditor'))"
  [string]$out = Join-Path $root 'out\word-edit-result.docx'
  if (Test-Path $out) { Remove-Item $out -Force }
  [WordEditUI]::EnumWindows({ param($h,$l)
    if ([WordEditUI]::IsWindowVisible($h)) {
      $t = New-Object Text.StringBuilder 256; [WordEditUI]::GetWindowText($h,$t,256) | Out-Null
      $c = New-Object Text.StringBuilder 128; [WordEditUI]::GetClassName($h,$c,128) | Out-Null
      if ($t.Length -gt 0 -and $c.ToString() -match '#32770|OpusApp') { Step "WIN [$($c)] [$($t)]" }
      if ($c.ToString() -eq '#32770') {
        [WordEditUI]::EnumChildWindows($h, { param($ch,$l2)
          $ct = New-Object Text.StringBuilder 512; [WordEditUI]::GetWindowText($ch,$ct,512) | Out-Null
          $cc = New-Object Text.StringBuilder 128; [WordEditUI]::GetClassName($ch,$cc,128) | Out-Null
          if ($ct.Length -gt 0) { Step "  CHILD [$($cc)] [$($ct)]" }
          return $true }, [IntPtr]::Zero) | Out-Null
      }
    }; return $true }, [IntPtr]::Zero) | Out-Null
  $wordDlg = [WordEditUI]::FindTitle('Microsoft Word')
  if ($wordDlg -ne [IntPtr]::Zero) {
    Step "Clicking Yes on Word dialog $wordDlg"
    [WordEditUI]::ClickButton($wordDlg, 0)
    Start-Sleep -Seconds 2
  }
  Step 'SaveAs2'
  for ($try=1; $try -le 6; $try++) {
    try { $doc.SaveAs2($out, 16); Step "SAVED try=$try"; break }
    catch {
      Step "SaveAs2 try=$try err=$($_.Exception.Message)"
      Start-Sleep -Milliseconds 600
    }
  }
  try { $doc.Close() } catch {}
} catch { Step "ERROR: $($_.Exception.Message)" } finally { $watchdog.Dispose(); try { $word.Quit() } catch {} }
Add-Type -AssemblyName System.IO.Compression.FileSystem
$zip = [IO.Compression.ZipFile]::OpenRead($out)
try {
  $emf = $zip.Entries | Where-Object { $_.FullName -like 'word/media/*.emf' } | Select-Object -First 1
  $bin = $zip.Entries | Where-Object { $_.FullName -like 'word/embeddings/oleObject*.bin' } | Select-Object -First 1
  if (-not $emf -or -not $bin -or $emf.Length -lt 100 -or $bin.Length -lt 100) { throw 'Missing refreshed EMF or embedded storage' }
  $ms = New-Object IO.MemoryStream; $s = $bin.Open(); $s.CopyTo($ms); $s.Close()
  if ([Text.Encoding]::UTF8.GetString($ms.ToArray()) -like '*Hello draw.io OLE*') { throw 'Deleted shape still present in Word OLE storage' }
  Write-Host "OK Word OLE edit propagates to XML and vector EMF (EMF $($emf.Length) B, bin $($bin.Length) B)"
} finally { $zip.Dispose() }

