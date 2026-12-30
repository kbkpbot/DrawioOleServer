$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
& (Join-Path $root 'out\DrawioOleServer.Tests.exe') file
if ($LASTEXITCODE -ne 0) { throw 'Clipboard / IPersistFile tests failed' }
