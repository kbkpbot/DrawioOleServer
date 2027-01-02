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
# Support both the repository layout (binaries under out\) and the release ZIP
# layout (binaries, webapp and scripts at the package root).
$binDir = $null
foreach ($candidate in @((Join-Path $root 'out'), $root)) {
  if ((Test-Path (Join-Path $candidate 'DrawioOleServer.exe')) -and
      (Test-Path (Join-Path $candidate 'DrawioOleHandler.dll'))) {
    $binDir = $candidate
    break
  }
}
if (-not $binDir) {
  $build = Join-Path $root 'build.ps1'
  if (-not (Test-Path $build)) { throw 'Missing DrawioOleServer.exe / DrawioOleHandler.dll in package' }
  & $build -Target All
  if ($LASTEXITCODE -ne 0) { throw 'Build failed' }
  $binDir = Join-Path $root 'out'
  if (-not (Test-Path (Join-Path $binDir 'DrawioOleHandler.dll'))) { throw 'Build did not produce DrawioOleHandler.dll' }
}
New-Item -ItemType Directory -Force $dest | Out-Null
Copy-Item (Join-Path $binDir 'DrawioOleServer.exe') $dest -Force
Copy-Item (Join-Path $binDir '*.dll') $dest -Force
Copy-Item (Join-Path $binDir 'webapp') $dest -Recurse -Force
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
} else {
  # HKCU registration shadows HKLM; warn if a per-user copy will be activated instead.
  $uk = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey('Software\Classes\CLSID\{9C4A6E10-3B7D-4F25-8A91-2E6D5B8C0F13}\LocalServer32')
  if ($null -ne $uk) {
    $uval = [string]$uk.GetValue('')
    $uk.Close()
    $want = '"' + (Join-Path $dest 'DrawioOleServer.exe') + '"'
    if ($uval -ne $want) {
      Write-Host ("WARNING: a per-user registration exists and points to: " + $uval)
      Write-Host "         It takes precedence over this machine-wide install for the current user."
      Write-Host "         Run scripts\register.ps1 -Unregister as the user to remove it."
    }
  }
}
& (Join-Path $root 'scripts\register.ps1') -Machine:$Machine -ExePath (Join-Path $dest 'DrawioOleServer.exe')
if (-not $?) { throw 'Registration failed' }
& (Join-Path $root 'scripts\verify-registry.ps1') -Machine:$Machine -ExePath (Join-Path $dest 'DrawioOleServer.exe')
Write-Host "INSTALLED $dest"
