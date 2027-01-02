$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms, System.Drawing, System.IO.Compression.FileSystem
Add-Type @'
using System; using System.Text; using System.Collections.Generic; using System.Runtime.InteropServices;
public class WFileInsert {
  public delegate bool E(IntPtr h,IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumWindows(E cb,IntPtr l);
  [DllImport("user32.dll")] public static extern int GetClassName(IntPtr h,StringBuilder s,int n);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern bool GetClientRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern bool ClientToScreen(IntPtr h, ref POINT p);
  [StructLayout(LayoutKind.Sequential)] public struct POINT { public int X,Y; }
  [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr h,IntPtr after,int x,int y,int cx,int cy,uint flags);
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern void SwitchToThisWindow(IntPtr h,bool alt);
  [DllImport("user32.dll")] public static extern bool SetCursorPos(int x,int y);
  [DllImport("user32.dll")] public static extern void mouse_event(uint f,uint dx,uint dy,uint d,IntPtr e);
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L,T,R,B; }
  public static IntPtr Find(string cls){ IntPtr f=IntPtr.Zero;
    EnumWindows((h,l)=>{ var c=new StringBuilder(128); GetClassName(h,c,128);
      if(c.ToString()==cls && IsWindowVisible(h)){f=h;return false;} return true;},IntPtr.Zero); return f; }
  public static void Focus(IntPtr h){ SetWindowPos(h,new IntPtr(-1),0,0,0,0,0x0043);
    for(int i=0;i<20;i++){ SwitchToThisWindow(h,true); SetForegroundWindow(h); System.Threading.Thread.Sleep(150);} }
  public static void Click(int x,int y){ SetCursorPos(x,y); mouse_event(2,0,0,0,IntPtr.Zero); mouse_event(4,0,0,0,IntPtr.Zero); }
}
'@
function Stop-StaleWord {
  Get-CimInstance Win32_Process -Filter "Name='WINWORD.EXE' OR Name='DrawioOleServer.exe'" |
    Where-Object { $_.CommandLine -match 'Automation|-Embedding' } |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
}
$watchdog = New-Object System.Threading.Timer({ param($s) Stop-StaleWord; Stop-Process -Id $PID -Force }, $null, 90000, [Threading.Timeout]::Infinite)
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
. (Join-Path $root 'scripts\_sample.ps1')
$out = Join-Path $root 'out'
$file = Get-SampleDiagram $root
if (-not (Test-Path $file)) { throw "Missing fixture $file" }
$target = Join-Path $out 'word-file-insert-result.docx'
if (Test-Path $target) { Remove-Item $target -Force }
Stop-StaleWord
Start-Sleep -Seconds 2
Remove-Item "$env:LOCALAPPDATA\Microsoft\Office\UnsavedFiles\*.asd" -Force -ErrorAction SilentlyContinue
$w = New-Object -ComObject Word.Application
$w.Visible = $true; $w.DisplayAlerts = 0
try { $w.Options.SaveInterval = 0 } catch {}
try {
  $doc = $w.Documents.Add()
  $sh = $doc.InlineShapes.AddOLEObject('DrawioOle.Document', $file, $false)
  $sh.OLEFormat.DoVerb(-2)
  $h=[IntPtr]::Zero
  for($i=0;$i -lt 60 -and $h -eq [IntPtr]::Zero;$i++){ Start-Sleep -Milliseconds 250; $h=[WFileInsert]::Find('DrawioOleEditor') }
  if($h -eq [IntPtr]::Zero){ throw 'Editor window not found' }
  [WFileInsert]::Focus($h); Start-Sleep -Seconds 5
  $b=[System.Windows.Forms.Screen]::PrimaryScreen.Bounds
  $bmp=New-Object System.Drawing.Bitmap $b.Width,$b.Height
  $g=[System.Drawing.Graphics]::FromImage($bmp)
  $g.CopyFromScreen($b.X,$b.Y,0,0,$b.Size)
  $bmp.Save((Join-Path $out 'word-file-handler-editor.png'),[System.Drawing.Imaging.ImageFormat]::Png)
  $g.Dispose()
  $cr=New-Object WFileInsert+RECT; [WFileInsert]::GetClientRect($h,[ref]$cr)|Out-Null
  $pt=New-Object WFileInsert+POINT; $pt.X=[int]($cr.Right*0.65); $pt.Y=[int]($cr.Bottom*0.5)
  [WFileInsert]::ClientToScreen($h,[ref]$pt)|Out-Null
  [WFileInsert]::Focus($h)
  [WFileInsert]::Click($pt.X,$pt.Y)
  Start-Sleep -Milliseconds 600
  [System.Windows.Forms.SendKeys]::SendWait('^a'); Start-Sleep -Milliseconds 400
  [System.Windows.Forms.SendKeys]::SendWait('{DEL}'); Start-Sleep -Seconds 3
  [System.Windows.Forms.SendKeys]::SendWait('^s')
  for($i=0;$i -lt 40 -and [WFileInsert]::Find('DrawioOleEditor') -ne [IntPtr]::Zero;$i++){ Start-Sleep -Milliseconds 250 }
  [string]$savePath = $target
  $doc.SaveAs2($savePath, 16)
  try { $doc.Close() } catch {}
} finally { $watchdog.Dispose(); try { $w.Quit() } catch {} }
$z=[IO.Compression.ZipFile]::OpenRead($target)
try {
  $e=$z.Entries|Where-Object{$_.FullName -like 'word/embeddings/oleObject*.bin'}|Select-Object -First 1
  $m=$z.Entries|Where-Object{$_.FullName -like 'word/media/*.emf'}|Select-Object -First 1
  if(-not $e -or -not $m){ throw 'Missing OLE bin or EMF in docx' }
  $ms=New-Object IO.MemoryStream; $s=$e.Open(); $s.CopyTo($ms); $s.Close()
  $txt=[Text.Encoding]::UTF8.GetString($ms.ToArray())
  if($e.Length -lt 100 -or $m.Length -ne 128 -or $txt.Contains('Hello draw.io OLE')){
    throw "Word file-insert save-back failed: emf=$($m.Length) bin=$($e.Length) hasHello=$($txt.Contains('Hello draw.io OLE'))"
  }
  Write-Host "OK Word file-insert edit propagates (emf=$($m.Length) bin=$($e.Length))"
} finally { $z.Dispose() }
