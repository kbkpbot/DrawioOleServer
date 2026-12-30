param([switch]$Unregister, [switch]$Machine)
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$base = if ($Machine) { 'HKLM:\SOFTWARE\Classes' } else { 'HKCU:\Software\Classes' }
$clsid = '{9C4A6E10-3B7D-4F25-8A91-2E6D5B8C0F13}'
$handler = '{2F1A9E40-8B31-4C7D-9E52-6A1B3C4D5E60}'
$cat = '{89BCB740-6119-101A-BCB7-00DD010655AF}'
$exe = "`"$root\out\DrawioOleServer.exe`""
if ($Unregister) {
  Remove-Item "$base\CLSID\$clsid" -Recurse -Force -ErrorAction SilentlyContinue
  Remove-Item "$base\DrawioOle.Document" -Recurse -Force -ErrorAction SilentlyContinue
  Remove-Item "$base\CLSID\$handler" -Recurse -Force -ErrorAction SilentlyContinue
  Remove-Item "$base\.drawio" -Recurse -Force -ErrorAction SilentlyContinue
} else {
  $hive = if ($Machine) { [Microsoft.Win32.Registry]::LocalMachine } else { [Microsoft.Win32.Registry]::CurrentUser }
  $hiveRoot = if ($Machine) { 'SOFTWARE\Classes' } else { 'Software\Classes' }
  function Set-Reg([string]$sub, [string]$name, [string]$value) {
    $k = $hive.CreateSubKey((Join-Path $hiveRoot $sub))
    if ($name -eq '(default)') { $k.SetValue('', $value, [Microsoft.Win32.RegistryValueKind]::String) }
    else { $k.SetValue($name, $value, [Microsoft.Win32.RegistryValueKind]::String) }
    $k.Close()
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
  # OLE persistent handler so Office "Create from file" calls our IPersistFile for .drawio
  Set-Reg ".drawio" '(default)' 'DrawioOle.Document'
  Set-Reg ".drawio" 'PersistentHandler' $handler
  Set-Reg "CLSID\$handler" '(default)' 'Draw.io Persistent Handler'
  Set-Reg "CLSID\$handler\PersistentAddinsRegistered\$cat" '(default)' $clsid
}
