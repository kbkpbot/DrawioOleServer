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
foreach ($rel in @('webapp\index.html', 'out\webapp\index.html')) {
  $f = Join-Path $root $rel
  if (-not (Test-Path $f)) { throw "Missing $f" }
  $text = [IO.File]::ReadAllText($f)
  # 24.x injects the CSP as an escaped JS string via mxmeta(); 33.x uses an HTML meta tag.
  if ($text -notmatch "connect-src.*'self';\s*img-src.*'self' data:;") { throw "Offline CSP missing in $f" }
  if ($text -match 'fonts\.googleapis\.com|https://\*\.draw\.io|img-src \*') { throw "External CSP allowance in $f" }
}
$src = Join-Path $root 'src\DrawioOleServer\EditorWindow.cs'
$srcText = [IO.File]::ReadAllText($src)
if ($srcText -notmatch 'AddWebResourceRequestedFilter' -or $srcText -notmatch 'CreateWebResourceResponse') {
  throw 'WebView2 external request blocker missing'
}
foreach ($n in @('NOTICE', 'LICENSE', 'LICENSE-MS-PL.txt', 'LICENSE-MIT.txt')) {
  if (-not (Test-Path (Join-Path $root $n))) { throw "Missing license file $n" }
}
Write-Host 'OFFLINE CHECK OK'
