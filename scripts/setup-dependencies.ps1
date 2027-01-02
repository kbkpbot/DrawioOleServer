param([string]$Asar, [string]$VisualStudio)
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$vendor = Join-Path $root 'vendor'; New-Item -ItemType Directory -Force $vendor | Out-Null
$webapp = Join-Path $root 'webapp'; New-Item -ItemType Directory -Force $webapp | Out-Null

# 1) Extract draw.io webapp from asar (16-byte prefix + JSON header)
function Find-DrawioAsar {
  $candidates = @(
    $env:DRAWIO_OLE_ASAR,
    (Join-Path $env:ProgramFiles 'draw.io\resources\app.asar'),
    (Join-Path ${env:ProgramFiles(x86)} 'draw.io\resources\app.asar'),
    (Join-Path $env:LOCALAPPDATA 'Programs\draw.io\resources\app.asar')
  )
  $cmd = Get-Command drawio.exe -ErrorAction SilentlyContinue
  if ($cmd) { $candidates += (Join-Path (Split-Path $cmd.Source -Parent) 'resources\app.asar') }
  foreach ($p in $candidates) { if ($p -and (Test-Path $p)) { return $p } }
  throw 'draw.io Desktop app.asar not found. Install draw.io Desktop or pass -Asar <path-to-app.asar>.'
}
function Find-VisualStudio {
  if ($VisualStudio -and (Test-Path $VisualStudio)) { return $VisualStudio }
  $vswhere = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio\Installer\vswhere.exe'
  if (Test-Path $vswhere) {
    $path = & $vswhere -latest -products * -requires Microsoft.Component.MSBuild -property installationPath
    if ($path) { return $path }
  }
  foreach ($edition in @('Community', 'Professional', 'Enterprise', 'BuildTools')) {
    $candidate = Join-Path $env:ProgramFiles "Microsoft Visual Studio\2022\$edition"
    if (Test-Path $candidate) { return $candidate }
  }
  throw 'Visual Studio not found. Install VS 2022 or pass -VisualStudio <path>.'
}
$asar = if ($Asar) { $Asar } else { Find-DrawioAsar }
if (-not (Test-Path $asar)) { throw "app.asar not found: $asar" }
$env:DRAWIO_ASAR_PATH = $asar
$env:DRAWIO_WEBAPP_PATH = $webapp
$py = @"
import json, os
p = os.environ['DRAWIO_ASAR_PATH']; out = os.environ['DRAWIO_WEBAPP_PATH']
with open(p,'rb') as f:
    f.read(16)
    hdr,end = json.JSONDecoder().raw_decode(f.read(1400000).decode('utf-8',errors='replace'))
base = 16 + ((end + 3) // 4) * 4
node = hdr
for k in ['drawio','src','main','webapp']: node = node['files'][k]
def extract(node, rel):
    for k,v in node.get('files',{}).items():
        path = os.path.join(out, rel, k)
        if 'files' in v:
            os.makedirs(path, exist_ok=True); extract(v, os.path.join(rel,k))
        else:
            os.makedirs(os.path.dirname(path), exist_ok=True)
            with open(p,'rb') as f: f.seek(base+int(v['offset'])); data=f.read(v['size'])
            with open(path,'wb') as w: w.write(data)
extract(node,'')
print('webapp extracted')
"@
$py | python -
Remove-Item Env:DRAWIO_ASAR_PATH, Env:DRAWIO_WEBAPP_PATH -ErrorAction SilentlyContinue
if (-not (Test-Path (Join-Path $webapp 'index.html'))) { throw 'webapp extraction failed' }

# Neutralize external URL placeholders inherited from the desktop build (fully offline mode)
$pre = Join-Path $webapp 'js\PreConfig.js'
if (-not (Test-Path $pre)) { throw 'PreConfig.js missing in extracted webapp' }
$preText = [IO.File]::ReadAllText($pre)
$preText = [regex]::Replace($preText, "(window\.\w+_URL\s*=\s*)'REPLACE_WITH_YOUR_[^']*'", '${1}null')
# draw.io 33.x removed PLANT_URL; keep an explicit null for verify-offline.ps1 and safety.
if ($preText -notmatch 'window\.PLANT_URL\s*=') {
  $preText = $preText.Replace('window.DRAWIO_BASE_URL', "window.PLANT_URL = null;`r`nwindow.DRAWIO_BASE_URL")
}
[IO.File]::WriteAllText($pre, $preText)
if ($preText -match 'REPLACE_WITH_YOUR_') { throw 'Offline URL placeholders remain in PreConfig.js' }

# Tighten the bundled CSP: the stock draw.io policy allows draw.io/diagrams.net/Google Fonts
# and arbitrary external images. We enforce a hard offline boundary in WebView2 as well.
# 24.x injects CSP in index.html via mxmeta(); 33.x moves it to bootstrap.js (Electron-only),
# so inject a strict HTML meta tag in that case.
$idx = Join-Path $webapp 'index.html'
if (-not (Test-Path $idx)) { throw 'index.html missing in extracted webapp' }
$idxText = [IO.File]::ReadAllText($idx)
$strictCsp = "connect-src \'self\'; img-src \'self\' data:; media-src \'self\' data:; font-src \'self\' data:; frame-src \'none\'; style-src \'self\' \'unsafe-inline\';"
if ($idxText -match "connect-src[^;]*; img-src[^;]*;") {
  $idxText = [regex]::Replace($idxText, "connect-src[^;]*; img-src[^;]*; media-src[^;]*; font-src[^;]*; frame-src[^;]*; style-src[^;]*;", $strictCsp)
} else {
  $cspPlain = $strictCsp.Replace("\'", "'")
  $meta = '<meta http-equiv="Content-Security-Policy" content="default-src ''self''; script-src ''self'' ''unsafe-inline'' ''unsafe-eval''; ' +
          $cspPlain + ' base-uri ''none''; child-src ''self''; object-src ''none'';">'
  $idxText = $idxText.Replace('<meta charset="utf-8">', ('<meta charset="utf-8">' + "`r`n    " + $meta))
}
[IO.File]::WriteAllText($idx, $idxText)
if ($idxText -notmatch "connect-src.*'self';\s*img-src.*'self' data:;") { throw 'Offline CSP not applied to index.html' }

# 2) Download NuGet packages and extract runtime DLLs (pinned SHA256)
function Get-NugetDll($id, $version, $entry, $target, $sha256) {
  $zip = Join-Path $env:TEMP "$id.$version.nupkg"
  Invoke-WebRequest -Uri "https://api.nuget.org/v3-flatcontainer/$id/$version/$id.$version.nupkg" -OutFile $zip -UseBasicParsing
  Add-Type -AssemblyName System.IO.Compression.FileSystem
  $z = [IO.Compression.ZipFile]::OpenRead($zip)
  try {
    $e = $z.Entries | Where-Object FullName -eq $entry
    if ($null -eq $e) { throw "Missing entry $entry in $id.$version.nupkg" }
    $dest = Join-Path $vendor $target
    [IO.Compression.ZipFileExtensions]::ExtractToFile($e, $dest, $true)
  } finally { $z.Dispose() }
  $actual = (Get-FileHash $dest -Algorithm SHA256).Hash.ToLowerInvariant()
  if ($actual -ne $sha256) { throw "SHA256 mismatch for $target : $actual (expected $sha256)" }
}
Get-NugetDll 'svg' '3.4.8' 'lib/net472/Svg.dll' 'Svg.dll' '59c0e607adc9dd23ac979b665b149b12bc7b82f01b8631769f3af8d85c3c3988'
Get-NugetDll 'excss' '4.2.3' 'lib/net48/ExCSS.dll' 'ExCSS.dll' 'f86616ea8327107f918fe4eb08040f6d50ea4d765f6f9ec521643ea2aad8c480'
Get-NugetDll 'system.memory' '4.5.5' 'lib/net461/System.Memory.dll' 'System.Memory.dll' 'bf3fb84664f4097f1a8a9bc71a51dcf8cf1a905d4080a4d290da1730866e856f'
Get-NugetDll 'system.runtime.compilerservices.unsafe' '4.5.3' 'lib/netstandard2.0/System.Runtime.CompilerServices.Unsafe.dll' 'System.Runtime.CompilerServices.Unsafe.dll' 'bfc8f02a96934786ca5a0514a3b657021c12542e215e94b78fdcc74bfeffe3d3'
Get-NugetDll 'system.numerics.vectors' '4.5.0' 'lib/net46/System.Numerics.Vectors.dll' 'System.Numerics.Vectors.dll' '1d3ef8698281e7cf7371d1554afef5872b39f96c26da772210a33da041ba1183'
$vs = Find-VisualStudio
$coreDll = Join-Path $vs 'Common7\IDE\PrivateAssemblies\Microsoft.Web.WebView2.Core.dll'
$loaderDll = Join-Path $vs 'Common7\IDE\CommonExtensions\Microsoft\Markdown\runtimes\win-x64\native\WebView2Loader.dll'
if (-not (Test-Path $coreDll)) { throw "WebView2 Core interop DLL not found: $coreDll" }
if (-not (Test-Path $loaderDll)) { throw "WebView2Loader.dll not found: $loaderDll" }
Copy-Item $coreDll $vendor -Force
Copy-Item $loaderDll $vendor -Force
Get-ChildItem $vendor | Select-Object Name, Length
