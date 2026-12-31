$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$preFiles = @((Join-Path $root 'webapp\js\PreConfig.js'), (Join-Path $root 'out\webapp\js\PreConfig.js'))
foreach ($f in $preFiles) {
  if (-not (Test-Path $f)) { throw "Missing $f" }
  $text = Get-Content $f -Raw
  if ($text -match 'REPLACE_WITH_YOUR_') { throw "External URL placeholder in $f" }
  if ($text -notmatch 'window\.EXPORT_URL\s*=\s*null;') { throw "EXPORT_URL not null in $f" }
  if ($text -notmatch 'window\.PLANT_URL\s*=\s*null;') { throw "PLANT_URL not null in $f" }
  if ($text -notmatch "urlParams\['sync'\]\s*=\s*'manual';") { throw "sync not manual in $f" }
}
foreach ($n in @('NOTICE', 'LICENSE-Apache-2.0.txt', 'LICENSE-MS-PL.txt', 'LICENSE-MIT.txt')) {
  if (-not (Test-Path (Join-Path $root $n))) { throw "Missing license file $n" }
}
Write-Host 'OFFLINE CHECK OK'
