param([string]$Target = 'All', [switch]$Release)
$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
$out = Join-Path $root 'out'
New-Item -ItemType Directory -Force $out | Out-Null

# Discover Visual Studio / Roslyn without hardcoding an edition or install path.
function Find-VisualStudio {
  $vswhere = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio\Installer\vswhere.exe'
  if (Test-Path $vswhere) {
    $path = & $vswhere -latest -products * -requires Microsoft.Component.MSBuild -property installationPath
    if ($path) { return $path }
  }
  foreach ($edition in @('Community', 'Professional', 'Enterprise', 'BuildTools')) {
    $candidate = Join-Path $env:ProgramFiles "Microsoft Visual Studio\2022\$edition"
    if (Test-Path $candidate) { return $candidate }
  }
  throw 'Visual Studio with MSBuild/Roslyn not found. Install VS 2022 (any edition) with .NET desktop build tools.'
}
function Find-ReferenceAssemblies {
  $base = Join-Path ${env:ProgramFiles(x86)} 'Reference Assemblies\Microsoft\Framework\.NETFramework'
  foreach ($ver in @('v4.7.2', 'v4.8', 'v4.8.1')) {
    $p = Join-Path $base $ver
    if (Test-Path (Join-Path $p 'mscorlib.dll')) { return $p }
  }
  throw '.NET Framework 4.7.2+ reference assemblies not found. Install the .NET Framework 4.8 Developer Pack.'
}

$vs = Find-VisualStudio
$ref = Find-ReferenceAssemblies
$csc = Join-Path $vs 'MSBuild\Current\Bin\Roslyn\csc.exe'
if (-not (Test-Path $csc)) { $csc = Join-Path $vs 'MSBuild\15.0\Bin\Roslyn\csc.exe' }
if (-not (Test-Path $csc)) { throw "Roslyn csc.exe not found under $vs" }

# Emit a full Windows PDB next to each binary by default so WinDbg/cdb + SOS can map
# managed frames; pass -Release for an optimized build without debug symbols.
$debugArgs = if ($Release) { @('/optimize+', '/debug-') } else { @('/debug:full', '/optimize-', '/define:DEBUG;TRACE') }
$common = @('/nologo', '/nostdlib+', '/platform:x64') + $debugArgs + @(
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
if ($Target -in @('Handler', 'All')) {
  $vs = Find-VisualStudio
  $msvc = Get-ChildItem (Join-Path $vs 'VC\Tools\MSVC') -Directory |
    Sort-Object Name -Descending | Select-Object -First 1
  $vcvars = Join-Path $vs 'VC\Auxiliary\Build\vcvars64.bat'
  if (-not (Test-Path $vcvars)) { throw "vcvars64.bat not found: $vcvars" }
  $src = Join-Path $root 'src\OleHandler\DrawioOleHandler.cpp'
  $def = Join-Path $root 'src\OleHandler\DrawioOleHandler.def'
  $dll = Join-Path $out 'DrawioOleHandler.dll'
  $cmd = '"' + $vcvars + '" >nul && cl /nologo /LD /O2 /EHsc /DUNICODE /D_UNICODE /Fe:"' + $dll +
    '" /Fo:"' + (Join-Path $out 'DrawioOleHandler.obj') + '" "' + $src + '" /link /DEF:"' + $def +
    '" ole32.lib oleaut32.lib'
  & cmd.exe /c $cmd
  if ($LASTEXITCODE -ne 0 -or -not (Test-Path $dll)) { throw 'Handler DLL build failed' }
  Write-Host "HANDLER DLL: $dll ($([math]::Round((Get-Item $dll).Length / 1KB, 1)) KB)"
}
Copy-Item "$root\vendor\*.dll" $out -Force
# Always sync webapp so PreConfig.js / CSP fixes in the source tree reach the runtime folder.
if (Test-Path "$root\webapp") {
  if (-not (Test-Path "$out\webapp")) { New-Item -ItemType Directory -Force "$out\webapp" | Out-Null }
  Copy-Item "$root\webapp\*" "$out\webapp" -Recurse -Force
}
if (Test-Path "$root\fixtures") { Copy-Item "$root\fixtures" "$out\fixtures" -Recurse -Force }
