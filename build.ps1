param([string]$Target = 'All')
$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
$out = Join-Path $root 'out'
New-Item -ItemType Directory -Force $out | Out-Null
$ref = 'C:\Program Files (x86)\Reference Assemblies\Microsoft\Framework\.NETFramework\v4.7.2'
$csc = 'C:\Program Files\Microsoft Visual Studio\2022\Community\MSBuild\Current\Bin\Roslyn\csc.exe'
$common = @('/nologo', '/nostdlib+', '/platform:x64',
  "/r:$ref\mscorlib.dll", "/r:$ref\System.dll", "/r:$ref\System.Core.dll",
  "/r:$ref\System.Drawing.dll", "/r:$ref\System.Web.Extensions.dll", "/r:$ref\System.Xml.Linq.dll",
  "/r:$ref\System.Windows.Forms.dll")
if ($Target -in @('Server', 'All')) {
  $icon = Join-Path $root 'webapp\favicon.ico'
  $iconArg = if (Test-Path $icon) { "/win32icon:$icon" } else { '' }
  & $csc @common /target:winexe $iconArg "/out:$out\DrawioOleServer.exe" `
    "/r:$root\vendor\Microsoft.Web.WebView2.Core.dll" "/r:$root\vendor\Svg.dll" `
    (Get-ChildItem "$root\src\DrawioOleServer\*.cs" | ForEach-Object FullName)
  if ($LASTEXITCODE -ne 0) { throw 'Server build failed' }
}
if ($Target -in @('Tests', 'All')) {
  $sources = @(Get-ChildItem "$root\src\DrawioOleServer\*.cs") + @(Get-ChildItem "$root\tests\*.cs")
  $sources = $sources | ForEach-Object FullName
  & $csc @common /target:exe /main:RunTests "/out:$out\DrawioOleServer.Tests.exe" `
    "/r:$root\vendor\Microsoft.Web.WebView2.Core.dll" "/r:$root\vendor\Svg.dll" @sources
  if ($LASTEXITCODE -ne 0) { throw 'Tests build failed' }
}
Copy-Item "$root\vendor\*.dll" $out -Force
# Always sync webapp so PreConfig.js / CSP fixes in the source tree reach the runtime folder.
if (Test-Path "$root\webapp") {
  if (-not (Test-Path "$out\webapp")) { New-Item -ItemType Directory -Force "$out\webapp" | Out-Null }
  Copy-Item "$root\webapp\*" "$out\webapp" -Recurse -Force
}
if (Test-Path "$root\fixtures") { Copy-Item "$root\fixtures" "$out\fixtures" -Recurse -Force }
