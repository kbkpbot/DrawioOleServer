$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$dll = Join-Path $root 'out\DrawioOleHandler.dll'
if (-not (Test-Path $dll)) { throw "Missing handler DLL: $dll" }
$vs = & "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe" -latest -products * -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 -property installationPath
$msvc = Get-ChildItem (Join-Path $vs 'VC\Tools\MSVC') -Directory | Sort-Object Name -Descending | Select-Object -First 1
$dumpbin = Join-Path $msvc.FullName 'bin\Hostx64\x64\dumpbin.exe'
if (-not (Test-Path $dumpbin)) { throw "dumpbin not found: $dumpbin" }
$exports = & $dumpbin /EXPORTS $dll | Out-String
foreach ($fn in @('DllGetClassObject', 'DllCanUnloadNow', 'DllRegisterServer', 'DllUnregisterServer')) {
  if ($exports -notmatch "\b$fn\b") { throw "Missing export $fn" }
}
Write-Host "OK handler DLL exports ($((Get-Item $dll).Length) B)"
