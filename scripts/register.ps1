param([switch]$Unregister, [switch]$Machine)
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$base = if ($Machine) { 'HKLM:\SOFTWARE\Classes' } else { 'HKCU:\Software\Classes' }
$clsid = '{9C4A6E10-3B7D-4F25-8A91-2E6D5B8C0F13}'
$exe = "`"$root\out\DrawioOleServer.exe`""
if ($Unregister) {
  Remove-Item "$base\CLSID\$clsid" -Recurse -Force -ErrorAction SilentlyContinue
  Remove-Item "$base\DrawioOle.Document" -Recurse -Force -ErrorAction SilentlyContinue
} else {
  function Set-Reg([string]$sub, [string]$name, [string]$value) {
    $key = Join-Path $base $sub
    New-Item -Path $key -Force | Out-Null
    Set-ItemProperty -Path $key -Name $name -Value $value -Force
  }
  Set-Reg "CLSID\$clsid" '(default)' 'Draw.io Diagram'
  Set-Reg "CLSID\$clsid\LocalServer32" '(default)' $exe
  Set-Reg "CLSID\$clsid\InprocHandler32" '(default)' 'ole32.dll'
  Set-Reg "CLSID\$clsid\ProgID" '(default)' 'DrawioOle.Document'
  Set-Reg "CLSID\$clsid\Insertable" '(default)' ''
  Set-Reg "CLSID\$clsid\MiscStatus\1" '(default)' '131089'
  Set-Reg "CLSID\$clsid\DefaultIcon" '(default)' "$exe,0"
  Set-Reg "CLSID\$clsid\Verb\0" '(default)' '&Edit'
  Set-Reg "CLSID\$clsid\Verb\1" '(default)' '&Open'
  Set-Reg "DrawioOle.Document" '(default)' 'Draw.io Diagram'
  Set-Reg "DrawioOle.Document\CLSID" '(default)' $clsid
}
