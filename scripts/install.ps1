param([switch]$Uninstall, [switch]$Machine, [string]$Dest)
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$defaultDest = if ($Machine) { Join-Path $env:ProgramFiles 'DrawioOleServer' } else { Join-Path $env:LOCALAPPDATA 'DrawioOleServer' }
$dest = if ($Dest) { [IO.Path]::GetFullPath($Dest).TrimEnd('\') } else { $defaultDest }
if ($Uninstall) {
  & (Join-Path $root 'scripts\register.ps1') -Unregister -Machine:$Machine
  Remove-Item $dest -Recurse -Force -ErrorAction SilentlyContinue
  Write-Host 'UNINSTALLED'
  exit 0
}
if (-not (Test-Path (Join-Path $root 'out\DrawioOleServer.exe'))) {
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
& (Join-Path $root 'scripts\register.ps1') -Machine:$Machine -ExePath (Join-Path $dest 'DrawioOleServer.exe')
if (-not $?) { throw 'Registration failed' }
& (Join-Path $root 'scripts\verify-registry.ps1') -Machine:$Machine -ExePath (Join-Path $dest 'DrawioOleServer.exe')
Write-Host "INSTALLED $dest"
