param([string]$Version = 'latest')
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$out = Join-Path $root 'out'

& (Join-Path $root 'scripts\verify-offline.ps1')
& (Join-Path $root 'build.ps1') -Target All
if ($LASTEXITCODE -ne 0) { throw 'Build failed' }

$exe = Join-Path $out 'DrawioOleServer.exe'
if (-not (Test-Path $exe)) { throw "Missing $exe" }
$stage = Join-Path $out 'release-stage'
if (Test-Path $stage) { Remove-Item $stage -Recurse -Force }
New-Item -ItemType Directory -Force $stage | Out-Null

Copy-Item $exe $stage -Force
Copy-Item (Join-Path $out '*.dll') $stage -Force
Copy-Item (Join-Path $out 'webapp') (Join-Path $stage 'webapp') -Recurse -Force
foreach ($rel in @('README.md', 'NOTICE', 'LICENSE', 'LICENSE-MS-PL.txt', 'LICENSE-MIT.txt')) {
  Copy-Item (Join-Path $root $rel) $stage -Force
}
$scriptDir = Join-Path $stage 'scripts'
New-Item -ItemType Directory -Force $scriptDir | Out-Null
foreach ($s in @('install.ps1', 'register.ps1', 'verify-registry.ps1')) {
  Copy-Item (Join-Path (Join-Path $root 'scripts') $s) $scriptDir -Force
}

$zip = Join-Path $out "DrawioOleServer-$Version-win-x64.zip"
if (Test-Path $zip) { Remove-Item $zip -Force }
Add-Type -AssemblyName System.IO.Compression.FileSystem
[System.IO.Compression.ZipFile]::CreateFromDirectory($stage, $zip, [System.IO.Compression.CompressionLevel]::Optimal, $false)
Remove-Item $stage -Recurse -Force
$sizeMb = [math]::Round((Get-Item $zip).Length / 1MB, 1)
Write-Host "RELEASE ZIP: $zip ($sizeMb MB)"
