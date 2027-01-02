param([switch]$Uninstall, [switch]$Machine, [string]$Dest)
$ErrorActionPreference = 'Stop'
function Invoke-SafeRemove([string[]]$paths, [switch]$Recurse) {
  foreach ($path in $paths) {
    if (Test-Path $path) {
      if ($Recurse) { Remove-Item $path -Recurse -Force -ErrorAction SilentlyContinue }
      else { Remove-Item $path -Force -ErrorAction SilentlyContinue }
    }
  }
}
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$defaultDest = if ($Machine) { Join-Path $env:ProgramFiles 'DrawioOleServer' } else { Join-Path $env:LOCALAPPDATA 'DrawioOleServer' }
$dest = if ($Dest) { [IO.Path]::GetFullPath($Dest).TrimEnd('\') } else { $defaultDest }
if ($Uninstall) {
  & (Join-Path $root 'scripts\register.ps1') -Unregister -Machine:$Machine
  Invoke-SafeRemove @($dest) -Recurse
  Write-Host 'UNINSTALLED'
  exit 0
}
if (-not (Test-Path (Join-Path $root 'out\DrawioOleServer.exe')) -or
    -not (Test-Path (Join-Path $root 'out\DrawioOleHandler.dll'))) {
  & (Join-Path $root 'build.ps1') -Target All
}
New-Item -ItemType Directory -Force $dest | Out-Null
Copy-Item (Join-Path $root 'out\DrawioOleServer.exe') $dest -Force
Copy-Item (Join-Path $root 'out\*.dll') $dest -Force
Copy-Item (Join-Path $root 'out\webapp') $dest -Recurse -Force
Copy-Item (Join-Path $root 'NOTICE') $dest -Force
Copy-Item (Join-Path $root 'LICENSE') $dest -Force
Copy-Item (Join-Path $root 'LICENSE-MS-PL.txt') $dest -Force
Copy-Item (Join-Path $root 'LICENSE-MIT.txt') $dest -Force
if (-not $Machine) {
  # If the per-user CLSID key is absent or COM's cached path resolves to the machine-wide
  # (HKLM) registration, activation can launch that older copy; warn so it can be updated.
  $mk = [Microsoft.Win32.Registry]::LocalMachine.OpenSubKey('SOFTWARE\Classes\CLSID\{9C4A6E10-3B7D-4F25-8A91-2E6D5B8C0F13}\LocalServer32')
  if ($null -ne $mk) {
    $mval = [string]$mk.GetValue('')
    $mk.Close()
    $want = '"' + (Join-Path $dest 'DrawioOleServer.exe') + '"'
    if ($mval -ne $want) {
      Write-Host ("WARNING: a machine-wide registration exists and points to: " + $mval)
      Write-Host "         COM activation may use that copy instead of this per-user install."
      Write-Host "         Run this script as administrator with -Machine to update it."
    }
  }
}
& (Join-Path $root 'scripts\register.ps1') -Machine:$Machine -ExePath (Join-Path $dest 'DrawioOleServer.exe')
if (-not $?) { throw 'Registration failed' }
& (Join-Path $root 'scripts\verify-registry.ps1') -Machine:$Machine -ExePath (Join-Path $dest 'DrawioOleServer.exe')
Write-Host "INSTALLED $dest"
