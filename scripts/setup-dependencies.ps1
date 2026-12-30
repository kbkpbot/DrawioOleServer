$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$vendor = Join-Path $root 'vendor'; New-Item -ItemType Directory -Force $vendor | Out-Null
$webapp = Join-Path $root 'webapp'; New-Item -ItemType Directory -Force $webapp | Out-Null

# 1) Extract draw.io webapp from asar (16-byte prefix + JSON header)
$asar = 'C:\Program Files\draw.io\resources\app.asar'
$py = @"
import json, os
p = r'$asar'; out = r'$webapp'
with open(p,'rb') as f:
    f.read(16)
    hdr,end = json.JSONDecoder().raw_decode(f.read(1400000).decode('utf-8',errors='replace'))
base = 16 + end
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
if (-not (Test-Path (Join-Path $webapp 'index.html'))) { throw 'webapp extraction failed' }

# 2) Download NuGet packages and extract runtime DLLs
function Get-NugetDll($id, $version, $entry, $target) {
  $zip = Join-Path $env:TEMP "$id.$version.nupkg"
  Invoke-WebRequest -Uri "https://api.nuget.org/v3-flatcontainer/$id/$version/$id.$version.nupkg" -OutFile $zip -UseBasicParsing
  Add-Type -AssemblyName System.IO.Compression.FileSystem
  $z = [IO.Compression.ZipFile]::OpenRead($zip)
  $e = $z.Entries | Where-Object FullName -eq $entry
  [IO.Compression.ZipFileExtensions]::ExtractToFile($e, (Join-Path $vendor $target), $true)
  $z.Dispose()
}
Get-NugetDll 'svg' '3.4.8' 'lib/net472/Svg.dll' 'Svg.dll'
Get-NugetDll 'excss' '4.2.3' 'lib/net48/ExCSS.dll' 'ExCSS.dll'
Get-NugetDll 'system.memory' '4.5.5' 'lib/net461/System.Memory.dll' 'System.Memory.dll'
Get-NugetDll 'system.runtime.compilerservices.unsafe' '4.5.3' 'lib/netstandard2.0/System.Runtime.CompilerServices.Unsafe.dll' 'System.Runtime.CompilerServices.Unsafe.dll'
Get-NugetDll 'system.numerics.vectors' '4.5.0' 'lib/net46/System.Numerics.Vectors.dll' 'System.Numerics.Vectors.dll'
$vs = 'C:\Program Files\Microsoft Visual Studio\2022\Community'
Copy-Item "$vs\Common7\IDE\PrivateAssemblies\Microsoft.Web.WebView2.Core.dll" $vendor -Force
Copy-Item "$vs\Common7\IDE\CommonExtensions\Microsoft\Markdown\runtimes\win-x64\native\WebView2Loader.dll" $vendor -Force
Get-ChildItem $vendor | Select-Object Name, Length
