# draw.io OLE 服务器 Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 构建 Windows 进程外 OLE 本地服务器，使 draw.io 图形可像 Visio 对象一样嵌入 Word/PPT，双击弹出独立编辑窗口并把真矢量 EMF 预览与 XML 回流到文档。

**Architecture:** 单个 x64 .NET Framework 4.8 进程外 COM 本地服务器，STA 主线程承载窗口/WebView2 与虚拟主机名映射，OLE 调用经 `RunOnSta` 封送；OLE 复合文档存 XML 与预览，预览由 SVG.NET 进程内转为真矢量 EMF/WMF（PNG-in-EMF 回退）。

**Tech Stack:** C# / .NET Framework 4.8、Win32 COM/OLE、WebView2 Core 1.0.2903.40、SVG.NET 3.4.8（MS-PL）、ExCSS 4.2.3、System.Memory 4.0.1.2、System.Runtime.CompilerServices.Unsafe 4.0.4.1、VS 2022 Roslyn `csc.exe` + PowerShell 测试脚本。

**Spec:** `docs/superpowers/specs/2026-12-30-ole-drawio-server-design.md`

> **状态（2026-12-31）：** 8 个任务已实施完成；下方复选框保留为历史实施快照，未逐项回填。实现与设计的最终差异以设计规格和 `docs/HANDOVER.md` 为准。

## Global Constraints

- 目标平台：Windows x64，.NET Framework 4.8（引用程序集 v4.7.2 编译），Office 16（Word/PPT）。
- COM 注册必须包含 `InprocHandler32 = ole32.dll`、`Insertable`、`LocalServer32`、`ProgID = DrawioOle.Document`、`Verb\0 = &Edit`、`Verb\1 = &Open`、`MiscStatus\1 = 131089`。
- 编译产物必须为 `/target:winexe`（禁止弹出控制台窗口），以 `-Embedding` 启动时由 COM 激活。
- OLE 调用落在 MTA RPC 线程；窗口创建与 WebView2 操作必须在 STA 线程执行，`RunOnSta` 在已处于 STA 线程时直接执行，禁止自锁。
- 不使用内置 HTTP 服务；通过 `CoreWebView2.SetVirtualHostNameToFolderMapping("drawio.ole.local", <webapp>, CoreWebView2HostResourceAccessKind.Allow)` 映射本地目录。
- 预览转换主路径为 SVG.NET 3.4.8 进程内真矢量 EMF/WMF，必须随包附带 `Svg.dll`、`ExCSS.dll`、`System.Memory.dll`、`System.Runtime.CompilerServices.Unsafe.dll`；回退为 PNG-in-EMF。不依赖 Inkscape / Java / LibreOffice。
- 不开发 Office COM 加载项；双击走独立顶层编辑窗口。
- 分发须包含 draw.io webapp（Apache-2.0）及许可/署名文件，并保留 SVG.NET 的 MS-PL 许可文本。

## Review Focus

| 风险输入/条件 | 期望行为 | 测试所在任务 |
| --- | --- | --- |
| 缺少 `System.Memory` / `Unsafe` 时 `SvgUnitConverter` 静默失败 | 启动自检立即报错，绝不产出空白 EMF | Task 4 Step 2、Step 6 |
| draw.io SVG 的 `<foreignObject>` 与 `<switch>` 回退 `<text>` | 预处理后文字与图形都进入 EMF | Task 4 Step 4 |
| PowerPoint 保存时请求 `CF_METAFILEPICT`（cf=3, `TYMED_MFPICT`） | 返回有效 WMF `METAFILEPICT`，`pptx/media/image*.emf` 被更新 | Task 5 Step 6、Task 6 Step 8 |
| 注册缺少 `InprocHandler32` 时 `OleCreate` 报 `REGDB_E_CLASSNOTREG` | 注册脚本写入该键，COM 契约测试断言 `OleCreate` 成功 | Task 2 Step 6、Task 5 Step 4 |
| `RunOnSta` 在 STA 线程（如 `WebMessageReceived`）被调用 | 直接执行而不投递消息自锁 | Task 6 Step 4 |
| 顶层窗口创建于 `ShowWindow` 之前导致 WebView2 子窗口隐藏 | 显式 `controller.IsVisible = true` 且窗口带 `WS_CLIPCHILDREN` | Task 6 Step 5 |

---

## 文件结构

```
E:\OLE\
  build.ps1                                   # 编译服务器与测试程序
  scripts\
    setup-dependencies.ps1                    # 解包 draw.io webapp + 下载/提取 vendor DLL
    register.ps1                              # 注册/注销 COM（HKCU 或 HKLM）
    verify-registry.ps1                       # 校验全部必需注册项
  src\DrawioOleServer\
    Program.cs                                # STA 启动、消息循环、RunOnSta、退出条件
    ComInterfaces.cs                          # 全部 COM 接口与 Win32 P/Invoke 声明
    ClassFactory.cs                           # IClassFactory 与活跃对象/锁计数
    OleStorage.cs                             # CFB 流读写、XML 压缩、默认图
    PreviewConverter.cs                       # IPreviewConverter、SVG 预处理、SVG.NET→EMF/WMF、PNG 回退
    OleObject.cs                              # IOleObject / IPersistStorage / IViewObject2 / IDataObject / 枚举器
    PersistFile.cs                            # IPersistFile 与 .drawio/.xml/xmlpng 解析
    EditorWindow.cs                           # 独立顶层窗口与 WebView2 生命周期
    EmbedBridge.cs                            # shim 注入与 embed=1&proto=json 消息处理
  tests\
    ComContract.cs                            # CoCreateInstance / OleCreate / EnumFormatEtc / EnumVerbs 测试
    StorageTests.cs                           # 流读写与 XML 往返测试
    PreviewTests.cs                           # SVG 预处理、SVG.NET→EMF/WMF、PNG 回退测试
    RunTests.cs                               # 测试入口，按参数分发
  fixtures\
    drawio-export.svg                          # 真实 draw.io 导出 SVG（含 foreignObject + text 回退）
  vendor\                                      # setup-dependencies.ps1 生成的 DLL
  webapp\                                      # setup-dependencies.ps1 生成的 draw.io webapp
```

---

### Task 1: 项目脚手架与依赖准备

**Files:**
- Create: `build.ps1`
- Create: `scripts/setup-dependencies.ps1`
- Create: `src/DrawioOleServer/Program.cs`（仅 STA 骨架与 `/reg` `/unreg` 占位入口，后续任务扩展）
- Test: `scripts/verify-registry.ps1`

**Interfaces:**
- Produces: `build.ps1` 接受 `-Target Server|Tests|All`，调用 VS 2022 Roslyn `csc.exe`，输出 `out/DrawioOleServer.exe` 与 `out/DrawioOleServer.Tests.exe`；所有 `vendor/` 与 `webapp/` 文件复制到 `out/`。
- Produces: `scripts/setup-dependencies.ps1` 从 `C:\Program Files\draw.io\resources\app.asar` 解包 `drawio/src/main/webapp` 到 `webapp/`，从 NuGet 下载 `Svg 3.4.8`、`ExCSS 4.2.3`、`System.Memory 4.5.5`（net461，程序集版本 4.0.1.2）、`System.Runtime.CompilerServices.Unsafe 4.5.3`（netstandard2.0，4.0.4.1）、`Microsoft.Web.WebView2.Core 1.0.2903.40`（来自 VS 2022 PrivateAssemblies），复制 `WebView2Loader.dll`（win-x64）到 `vendor/`。

- [ ] **Step 1: 写依赖准备脚本**

```powershell
# scripts/setup-dependencies.ps1
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$vendor = Join-Path $root 'vendor'; New-Item -ItemType Directory -Force $vendor | Out-Null
$webapp = Join-Path $root 'webapp'; New-Item -ItemType Directory -Force $webapp | Out-Null

# 1) 解包 draw.io webapp（asar header: 16 字节前缀 + JSON header）
$asar = 'C:\Program Files\draw.io\resources\app.asar'
python -c @"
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

# 2) NuGet 包下载与提取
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
$vs = 'C:\Program Files\Microsoft Visual Studio\2022\Community'
Copy-Item "$vs\Common7\IDE\PrivateAssemblies\Microsoft.Web.WebView2.Core.dll" $vendor -Force
Copy-Item "$vs\Common7\IDE\CommonExtensions\Microsoft\Markdown\runtimes\win-x64\native\WebView2Loader.dll" $vendor -Force
Get-ChildItem $vendor | Select-Object Name, Length
```

- [ ] **Step 2: 运行依赖脚本并核对版本**

Run: `powershell -NoProfile -ExecutionPolicy Bypass -File scripts/setup-dependencies.ps1`
Expected: `webapp/index.html` 存在；`vendor/` 含 6 个 DLL；`[Reflection.AssemblyName]::GetAssemblyName()` 显示 `System.Memory, Version=4.0.1.2` 与 `System.Runtime.CompilerServices.Unsafe, Version=4.0.4.1`。

- [ ] **Step 3: 写 build.ps1**

```powershell
# build.ps1
param([string]$Target = 'All')
$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot; $out = Join-Path $root 'out'
New-Item -ItemType Directory -Force $out | Out-Null
$ref = 'C:\Program Files (x86)\Reference Assemblies\Microsoft\Framework\.NETFramework\v4.7.2'
$csc = 'C:\Program Files\Microsoft Visual Studio\2022\Community\MSBuild\Current\Bin\Roslyn\csc.exe'
$common = @('/nologo','/nostdlib+','/platform:x64',
  "/r:$ref\mscorlib.dll","/r:$ref\System.dll","/r:$ref\System.Core.dll",
  "/r:$ref\System.Drawing.dll","/r:$ref\System.Web.Extensions.dll","/r:$ref\System.Xml.Linq.dll")
if ($Target -in @('Server','All')) {
  & $csc @common /target:winexe "/out:$out\DrawioOleServer.exe" `
    "/r:$root\vendor\Microsoft.Web.WebView2.Core.dll" "/r:$root\vendor\Svg.dll" `
    (Get-ChildItem "$root\src\DrawioOleServer\*.cs" | ForEach-Object FullName)
  if ($LASTEXITCODE -ne 0) { throw 'Server build failed' }
}
if ($Target -in @('Tests','All')) {
  & $csc @common /target:exe "/out:$out\DrawioOleServer.Tests.exe" `
    "/r:$root\vendor\Microsoft.Web.WebView2.Core.dll" "/r:$root\vendor\Svg.dll" `
    (Get-ChildItem "$root\tests\*.cs" | ForEach-Object FullName)
  if ($LASTEXITCODE -ne 0) { throw 'Tests build failed' }
}
Copy-Item "$root\vendor\*.dll" $out -Force
if (-not (Test-Path "$out\webapp")) { Copy-Item "$root\webapp" "$out\webapp" -Recurse }
```

- [ ] **Step 4: 写最小 Program.cs 并编译**

```csharp
// src/DrawioOleServer/Program.cs
using System;
using System.Runtime.InteropServices;
namespace DrawioOleServer {
  static class Program {
    [STAThread] static int Main(string[] args) {
      Console.WriteLine("DrawioOleServer stub");
      return 0;
    }
  }
}
```

Run: `powershell -NoProfile -ExecutionPolicy Bypass -File build.ps1 -Target Server`
Expected: `out/DrawioOleServer.exe` 生成，退出码 0。

- [ ] **Step 5: 提交**

```bash
git add build.ps1 scripts/setup-dependencies.ps1 src/DrawioOleServer/Program.cs
git commit -m "build: 搭建 OLE 服务器工程与依赖准备脚本"
```
（vendor/ 与 webapp/ 不提交到 git，由 setup-dependencies.ps1 生成；在 `.gitignore` 中加入 `out/`、`vendor/`、`webapp/`。）

---

### Task 2: COM 接口声明、类工厂、STA 宿主与注册

**Files:**
- Create: `.gitignore`
- Create: `src/DrawioOleServer/ComInterfaces.cs`（全部 `[ComImport]`、`Native` P/Invoke、结构体）
- Create: `src/DrawioOleServer/ClassFactory.cs`
- Modify: `src/DrawioOleServer/Program.cs`
- Create: `scripts/register.ps1`
- Create: `scripts/verify-registry.ps1`
- Test: `tests/ComContract.cs`、`tests/RunTests.cs`

**Interfaces:**
- Consumes: Task 1 的 `build.ps1` 与 `vendor/`。
- Produces:
  - `Native`: `S_OK`, `S_FALSE`, `E_NOTIMPL`, `E_FAIL`, `E_NOINTERFACE`, `DV_E_FORMATETC`, `CLSCTX_LOCAL_SERVER`, `REGCLS_MULTIPLEUSE`, `COINIT_APARTMENTTHREADED`, `RECT`, `SIZE`, `MSG`, `FORMATETC`, `STGMEDIUM`, `PAINTSTRUCT`, `WNDCLASS`, `OLEINPLACEFRAMEINFO`, `BITMAPINFO`, `METAFILEPICT`, P/Invoke 方法。
  - `IClassFactory`, `IOleObject`, `IPersistStorage`, `IPersistFile`, `IViewObject2`, `IDataObject`, `IOleInPlaceObject`, `IOleInPlaceActiveObject`, `IOleWindow`, `IOleClientSite`, `IAdviseSink`, `IEnumFORMATETC`, `IEnumOLEVERB`; `DrawioClassFactory` 实现 `IClassFactory`；`Program.RunOnSta(Action)`；`Program.ActiveObjects` / `Program.LockCount`。
  - CLSID 固定为 `{9C4A6E10-3B7D-4F25-8A91-2E6D5B8C0F13}`，ProgID `DrawioOle.Document`。

- [ ] **Step 1: 写 COM 接口与 Win32 声明**

`ComInterfaces.cs` 中所有接口均为 `[ComImport, InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]`，每个方法标 `[PreserveSig]` 并返回 `int` HRESULT，方法顺序必须与下方清单完全一致（含继承链基方法，顺序错误会导致调用错位）：

```
IClassFactory(2): CreateInstance, LockServer
IOleObject(21): SetClientSite, GetClientSite, SetHostNames, Close, SetMoniker,
  GetMoniker, InitFromData, GetClipboardData, DoVerb, EnumVerbs, Update,
  IsUpToDate, GetUserClassID, GetUserType, SetExtent, GetExtent, Advise,
  Unadvise, EnumAdvise, GetMiscStatus, SetColorScheme
IPersistStorage(7): GetClassID, IsDirty, InitNew, Load, Save, SaveCompleted, HandsOffStorage
IPersistFile(6): GetClassID, IsDirty, Load, Save, SaveCompleted, GetCurFile
IViewObject2(7): Draw, GetColorSet, Freeze, Unfreeze, SetAdvise, GetAdvise, GetExtent
IDataObject(9): GetData, GetDataHere, QueryGetData, GetCanonicalFormatEtc,
  SetData, EnumFormatEtc, DAdvise, DUnadvise, EnumDAdvise
IOleWindow(2): GetWindow, ContextSensitiveHelp
IOleInPlaceObject(6): GetWindow, ContextSensitiveHelp, InPlaceDeactivate,
  UIDeactivate, SetObjectRects, ReactivateAndUndo
IOleInPlaceActiveObject(7): GetWindow, ContextSensitiveHelp, TranslateAccelerator,
  OnFrameWindowActivate, OnDocWindowActivate, ResizeBorder, EnableModeless
IOleClientSite(6): SaveObject, GetMoniker, GetContainer, ShowObject,
  OnShowWindow, RequestNewObjectLayout
IAdviseSink(5): OnDataChange, OnViewChange, OnRename, OnSave, OnClose
IEnumFORMATETC(4): Next, Skip, Reset, Clone
IEnumOLEVERB(4): Next, Skip, Reset, Clone
```

`IEnumOLEVERB`：

```csharp
[ComImport, Guid("00000104-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IEnumOLEVERB {
    [PreserveSig] int Next(uint celt, IntPtr rgelt, out uint pceltFetched);
    [PreserveSig] int Skip(uint celt);
    [PreserveSig] int Reset();
    [PreserveSig] int Clone(out IEnumOLEVERB ppenum);
}
```

新增 `IPersistFile`（6 方法：`GetClassID`, `IsDirty`, `Load`, `Save`, `SaveCompleted`, `GetCurFile`）。

- [ ] **Step 2: 写失败测试（CoCreateInstance 全部接口）**

```csharp
// tests/ComContract.cs
static int TestAllInterfaces() {
  Guid clsid = new Guid("9C4A6E10-3B7D-4F25-8A91-2E6D5B8C0F13");
  Guid[] iids = {
    new Guid("00000000-0000-0000-C000-000000000046"), // IUnknown
    new Guid("00000112-0000-0000-C000-000000000046"), // IOleObject
    new Guid("0000010A-0000-0000-C000-000000000046"), // IPersistStorage
    new Guid("0000010B-0000-0000-C000-000000000046"), // IPersistFile
    new Guid("00000127-0000-0000-C000-000000000046"), // IViewObject2
    new Guid("0000010E-0000-0000-C000-000000000046"), // IDataObject
    new Guid("00000113-0000-0000-C000-000000000046"), // IOleInPlaceObject
  };
  foreach (var id in iids) {
    Guid iid = id; object o;
    Native.CoCreateInstance(ref clsid, IntPtr.Zero, Native.CLSCTX_LOCAL_SERVER, ref iid, out o);
    Marshal.ReleaseComObject(o);
  }
  return 0;
}
```

- [ ] **Step 3: 运行测试确认失败**

Run: `powershell -NoProfile -ExecutionPolicy Bypass -File build.ps1 -Target Tests; .\out\DrawioOleServer.Tests.exe com`
Expected: 失败（服务器尚未注册/未实现）。

- [ ] **Step 4: 实现 ClassFactory 与 STA 宿主**

`Program.cs`：`CoInitializeEx(STA)` → `s_staThreadId = Thread.CurrentThread.ManagedThreadId` → `InitStaPump()`（message-only 窗口 + `WM_APP+1` 任务投递）→ `CoRegisterClassObject(..., REGCLS_MULTIPLEUSE)` → `GetMessage` 循环；`RunOnSta` 若当前线程等于 `s_staThreadId` 则直接执行。全局 `ActiveObjects` 与 `LockCount` 均为 0 且无编辑窗口时 `CoRevokeClassObject` + `PostQuitMessage`。

`ClassFactory.cs`：`CreateInstance` 新建 `DrawioOleObject` 并增加 `ActiveObjects`（对象析构时递减）；`LockServer` 增减 `LockCount`。

- [ ] **Step 5: 写注册与校验脚本**

```powershell
# scripts/register.ps1
param([switch]$Unregister, [switch]$Machine)
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$base = if ($Machine) { 'HKLM:\SOFTWARE\Classes' } else { 'HKCU:\Software\Classes' }
$clsid = '{9C4A6E10-3B7D-4F25-8A91-2E6D5B8C0F13}'
$exe = "`"$root\out\DrawioOleServer.exe`""
if ($Unregister) {
  Remove-Item "$base\CLSID\$clsid" -Recurse -Force -ErrorAction SilentlyContinue
  Remove-Item "$base\DrawioOle.Document" -Recurse -Force -ErrorAction SilentlyContinue
} else {
  function Set-Reg([string]$sub, [string]$name, [string]$value) {
    $key = Join-Path $base $sub
    New-Item -Path $key -Force | Out-Null
    Set-ItemProperty -Path $key -Name $name -Value $value -Force
  }
  Set-Reg "CLSID\$clsid" '(default)' 'Draw.io Diagram'
  Set-Reg "CLSID\$clsid\LocalServer32" '(default)' $exe
  Set-Reg "CLSID\$clsid\InprocHandler32" '(default)' 'ole32.dll'
  Set-Reg "CLSID\$clsid\ProgID" '(default)' 'DrawioOle.Document'
  Set-Reg "CLSID\$clsid\Insertable" '(default)' ''
  Set-Reg "CLSID\$clsid\MiscStatus\1" '(default)' '131089'
  Set-Reg "CLSID\$clsid\DefaultIcon" '(default)' "$exe,0"
  Set-Reg "CLSID\$clsid\Verb\0" '(default)' '&Edit'
  Set-Reg "CLSID\$clsid\Verb\1" '(default)' '&Open'
  Set-Reg "DrawioOle.Document" '(default)' 'Draw.io Diagram'
  Set-Reg "DrawioOle.Document\CLSID" '(default)' $clsid
}
```

`scripts/verify-registry.ps1` 逐项断言上述 11 个键值（含 `InprocHandler32`、`MiscStatus\1`、`Verb`）；缺失任何一项退出码 1。

- [ ] **Step 6: 运行测试确认通过**

Run: `powershell -NoProfile -ExecutionPolicy Bypass -File scripts/register.ps1`; `powershell -NoProfile -ExecutionPolicy Bypass -File scripts/verify-registry.ps1`; `.\out\DrawioOleServer.Tests.exe com`
Expected: 注册校验通过；7 个接口全部 `OK`。

- [ ] **Step 7: 提交**

```bash
git add .gitignore src/DrawioOleServer/ComInterfaces.cs src/DrawioOleServer/ClassFactory.cs src/DrawioOleServer/Program.cs scripts/register.ps1 scripts/verify-registry.ps1 tests/ComContract.cs tests/RunTests.cs
git commit -m "feat: COM 接口、类工厂、STA 宿主与注册脚本"
```

---

### Task 3: OLE 存储层

**Files:**
- Create: `src/DrawioOleServer/OleStorage.cs`
- Test: `tests/StorageTests.cs`（扩展 `tests/RunTests.cs`）

**Interfaces:**
- Consumes: `Native` 结构体与 P/Invoke（Task 2）。
- Produces:
  - `public static class OleStorage`：`public const string Header = "DIOLE001";`；`public static byte[] Serialize(string diagramXml, byte[] previewPng, byte[] previewEmf, Size metric);` `public static DiagramData Deserialize(byte[] bytes);` `public static string DefaultDiagramXml { get; }`；`public static void SaveTo(IStorage stg, DiagramData data)`、`public static DiagramData LoadFrom(IStorage stg)`。
  - `public sealed class DiagramData { public string Xml; public byte[] PreviewPng; public byte[] PreviewEmf; public Size ExtentHimetric; public DateTime ModifiedUtc; }`
  - `IStorage` `[ComImport]` 接口含 `CreateStream/OpenStream/Commit` 等 15 方法，在 `OleStorage.cs` 内声明。

- [ ] **Step 1: 写失败测试**

```csharp
// tests/StorageTests.cs
var data = new DiagramData {
  Xml = "<mxfile host=\"DrawioOle\"><diagram id=\"d1\"><mxGraphModel/></diagram></mxfile>",
  PreviewPng = new byte[]{1,2,3}, PreviewEmf = new byte[]{4,5,6},
  ExtentHimetric = new Native.SIZE { cx = 10000, cy = 6000 },
  ModifiedUtc = new DateTime(2026,12,30,0,0,0,DateTimeKind.Utc)
};
byte[] bytes = OleStorage.Serialize(data.Xml, data.PreviewPng, data.PreviewEmf, data.ExtentHimetric);
var back = OleStorage.Deserialize(bytes);
Assert(back.Xml == data.Xml && back.PreviewPng.SequenceEqual(data.PreviewPng)
  && back.PreviewEmf.SequenceEqual(data.PreviewEmf) && back.ExtentHimetric.cx == 10000);
```

- [ ] **Step 2: 运行测试确认失败**

Run: `.\out\DrawioOleServer.Tests.exe storage`
Expected: 编译/运行失败（`OleStorage` 不存在）。

- [ ] **Step 3: 实现序列化与 IStorage 读写**

格式：`DIOLE001`(8B) + `uint flags`(4B, 0=明文/1=Deflate) + `int xmlLen` + UTF-8 XML（可选 Deflate） + `int pngLen` + PNG + `int emfLen` + EMF + `int cx,cy` + `long ticksUtc`。
`SaveTo(IStorage)`：写流 `DiagramXml`、`PreviewPng`、`PreviewEmf`、`Meta`，调用 `stg.Commit(0)`；`LoadFrom(IStorage)`：按流名读取，缺流时使用 `DefaultDiagramXml`。

- [ ] **Step 4: 运行测试确认通过**

Run: `powershell -NoProfile -ExecutionPolicy Bypass -File build.ps1 -Target All; .\out\DrawioOleServer.Tests.exe storage`
Expected: `PASS storage`。

- [ ] **Step 5: 提交**

```bash
git add src/DrawioOleServer/OleStorage.cs tests/StorageTests.cs tests/RunTests.cs
git commit -m "feat: OLE 复合文档存储序列化与 IStorage 读写"
```

---

### Task 4: 预览转换器（SVG.NET 真矢量 EMF + PNG 回退）

**Files:**
- Create: `src/DrawioOleServer/PreviewConverter.cs`
- Create: `fixtures/drawio-export.svg`
- Test: `tests/PreviewTests.cs`

**Interfaces:**
- Consumes: `Native.BITMAPINFO`, `CreateEnhMetaFile`, `CloseEnhMetaFile`, `GetEnhMetaFileBits`, `PlayEnhMetaFile`, `CreateMetaFile`, `CloseMetaFile`, `CreateDIBSection`, `StretchDIBits`; `Svg.SvgDocument`。
- Produces:
  - `public interface IPreviewConverter { PreviewResult Convert(string svg, byte[] pngFallback, Native.SIZE extentHimetric); }`
  - `public sealed class PreviewResult { public byte[] Emf; public byte[] Wmf; public bool IsVector; }`
  - `public sealed class SvgNetPreviewConverter : IPreviewConverter`；`public static class PreviewSelfCheck { public static void VerifyDependencies(); }`
  - `public static byte[] BuildMetafilePict(byte[] emf, byte[] png, int w, int h)`（返回 `HGLOBAL` 内含 `METAFILEPICT`）。

- [ ] **Step 1: 保存真实 draw.io SVG 夹具**

`fixtures/drawio-export.svg` 为 Spike2 导出的 SVG：`<svg ... viewBox="-0.5 -0.5 181 61">`，含 `<rect rx="9" fill="#dae8fc" stroke="#6c8ebf">`、`<switch><foreignObject>...<text>Hello draw.io OLE</text></switch>` 与末尾 `Text is not SVG` 提示 `<switch>`。

- [ ] **Step 2: 写失败测试（自检 + 矢量 EMF）**

```csharp
PreviewSelfCheck.VerifyDependencies(); // 缺 DLL 时抛异常
var result = new SvgNetPreviewConverter().Convert(File.ReadAllText("fixtures/drawio-export.svg"), null,
  new Native.SIZE { cx = 4783, cy = 1613 });
Assert(result.IsVector && result.Emf.Length > 1000 && result.Wmf.Length > 100);
// 回渲 EMF 到 Bitmap，断言非空白（存在 #dae8fc 像素）
```

- [ ] **Step 3: 运行测试确认失败**

Run: `.\out\DrawioOleServer.Tests.exe preview`
Expected: 失败（`PreviewConverter` 未实现）。

- [ ] **Step 4: 实现 SVG 预处理与 SVG.NET → EMF/WMF**

`PreprocessSvg(string svg)`：用 `XDocument.Parse`，删除所有 `LocalName=="foreignObject"` 节点，删除 `LocalName=="switch" && Value.Contains("Text is not SVG")` 的节点；从 `ViewBox` 取 `w/h`，`SvgDocument.FromSvg<SvgDocument>(xdoc.ToString())`，设 `Width/Height` 为像素、`ViewBox = new SvgViewBox(0,0,w,h)`。
`RenderToEmf`：`new Metafile(ms, hdcRef, new Rectangle(0,0,w,h), MetafileFrameUnit.Pixel, EmfType.EmfOnly)`，`Graphics.FromImage(mf)` 上调 `doc.Draw(g, new SizeF(w,h))`；`mf.GetHenhmetafile()` → `GetEnhMetaFileBits`。
`RenderToWmf`：`CreateMetaFile(null)` + `SetMapMode(MM_ANISOTROPIC)` + `SetWindowExtEx/SetViewportExtEx` + `PlayEnhMetaFile` → `CloseMetaFile`（或同一 SVG 渲染器录制），`GetMetaFileBitsEx` 备用。
失败时回退 `PngToEmf`/`BuildMetafilePict`（见 Spike2 `UpdateEmfFromPng` 与 `BuildMetafilePict`）。

- [ ] **Step 5: 运行测试确认通过并目视检查**

Run: `.\out\DrawioOleServer.Tests.exe preview`
Expected: `PASS preview`，输出 `out/preview-check.png`，目视确认圆角矩形与 "Hello draw.io OLE" 文字。

- [ ] **Step 6: 实现依赖自检**

`PreviewSelfCheck.VerifyDependencies()` 用 `Assembly.Load` 检查 `Svg`、`ExCSS`、`System.Memory, Version=4.0.1.2`、`System.Runtime.CompilerServices.Unsafe, Version=4.0.4.1`，并在测试与服务器启动时调用；缺失时抛明确异常（防止静默空白 EMF）。

- [ ] **Step 7: 提交**

```bash
git add src/DrawioOleServer/PreviewConverter.cs fixtures/drawio-export.svg tests/PreviewTests.cs
git commit -m "feat: SVG.NET 进程内真矢量 EMF/WMF 预览转换与 PNG 回退"
```

---

### Task 5: OLE 对象核心与 PowerPoint 插入/预览验证

**Files:**
- Create: `src/DrawioOleServer/OleObject.cs`
- Test: `tests/ComContract.cs`（扩展 `OleCreate`、`EnumFormatEtc`、`EnumVerbs`）、`scripts/test-ppt.ps1`

**Interfaces:**
- Consumes: Task 2–4 全部接口与 `IPreviewConverter`、`OleStorage`、`DiagramData`、Program.RunOnSta。
- Produces: `public class DrawioOleObject : IOleObject, IPersistStorage, IViewObject2, IDataObject, IOleInPlaceObject, IOleInPlaceActiveObject, IEnumOLEVERB`（枚举器可为内部辅助类）；`public PreviewResult CurrentPreview { get; }`；`public void ApplyEditorResult(string xml, string svg, byte[] png)`。

- [ ] **Step 1: 写 COM 契约失败测试（OleCreate + 格式枚举）**

```csharp
IStorage stg; Native.StgCreateDocfile(tempPath, 0x1000|0x2|0x10, 0, out stg);
Native.WriteClassStg(stg, ref clsid);
Guid iidPersist = new Guid("0000010A-0000-0000-C000-000000000046");
object obj;
Native.OleCreate(ref clsid, ref iidPersist, 0, IntPtr.Zero, IntPtr.Zero, stg, out obj);
Assert(obj != null);
// QueryInterface IDataObject → EnumFormatEtc(DATADIR_GET=1) → Next 应包含 cf=14 与 cf=3
```

- [ ] **Step 2: 运行测试确认失败**

Run: `.\out\DrawioOleServer.Tests.exe com`
Expected: 失败（`OleCreate` 返回 `REGDB_E_CLASSNOTREG` 或 `E_NOINTERFACE`）。

- [ ] **Step 3: 实现 DrawioOleObject 核心**

`IOleObject`：`SetClientSite`/`GetClientSite`、`SetHostNames`、`SetExtent`/`GetExtent`（HIMETRIC，默认 10000×6000）、`GetMiscStatus` 返回 `131089`、`GetUserClassID`/`GetUserType`、`Advise`/`Unadvise`、`EnumVerbs` 返回 `&Edit`/`&Open`、`DoVerb` 先调用 `EditorWindow.Open()`（Task 6 提供，测试期可用空桩）、`Close` 关闭窗口。
`IPersistStorage`：`InitNew` 用 `OleStorage.DefaultDiagramXml` + 预览转换器生成默认 EMF；`Save` 调 `OleStorage.SaveTo`；`Load` 调 `OleStorage.LoadFrom` 并重建预览。
`IViewObject2::Draw`：`PlayEnhMetaFile(hdcDraw, hemf, ref rc)`；`GetExtent` 返回 `m_extent`。
`IDataObject`：`EnumFormatEtc` 暴露 cf=14/`TYMED_ENHMF` 与 cf=3/`TYMED_MFPICT`；`QueryGetData`/`GetData` 分别返回新 `HENHMETAFILE` 与 `PreviewConverter.BuildMetafilePict`（`pUnkForRelease=null`）。

- [ ] **Step 4: 运行 COM 契约测试确认通过**

Run: `powershell -NoProfile -ExecutionPolicy Bypass -File build.ps1 -Target All; powershell -NoProfile -ExecutionPolicy Bypass -File scripts/register.ps1; .\out\DrawioOleServer.Tests.exe com`
Expected: `PASS com`；`OleCreate` 成功且两种格式均被枚举。

- [ ] **Step 5: 写 PowerPoint 插入与预览测试脚本**

```powershell
# scripts/test-ppt.ps1
$ppt = New-Object -ComObject PowerPoint.Application
$pres = $ppt.Presentations.Add(-1); $slide = $pres.Slides.Add(1,1)
$shape = $slide.Shapes.AddOLEObject(80,80,600,360,'DrawioOle.Document','',0,0)
$pres.SaveAs("$PSScriptRoot\..\out\insert.pptx", 24)
$pres.Close(); $ppt.Quit()
# 用 System.IO.Compression 断言 zip 内含 ppt/embeddings/oleObject1.bin 与 ppt/media/image1.emf
```

- [ ] **Step 6: 运行 PPT 测试确认预览写入**

Run: `powershell -NoProfile -ExecutionPolicy Bypass -File scripts/test-ppt.ps1`
Expected: `insert.pptx` 同时含 `oleObject1.bin` 与 `image1.emf`（EMF 头 `01 00 00 00`）。

- [ ] **Step 7: 提交**

```bash
git add src/DrawioOleServer/OleObject.cs tests/ComContract.cs scripts/test-ppt.ps1
git commit -m "feat: OLE 对象核心实现与 PowerPoint 插入预览验证"
```

---

### Task 6: 独立编辑窗口、WebView2 与 embed 协议回流

**Files:**
- Create: `src/DrawioOleServer/EditorWindow.cs`
- Create: `src/DrawioOleServer/EmbedBridge.cs`
- Modify: `src/DrawioOleServer/OleObject.cs`（`DoVerb` 接入 `EditorWindow.Open()`，`ApplyEditorResult` 触发 `OnViewChange` + `SaveObject`）
- Test: `scripts/test-ppt-edit.ps1`、`tests/EditorTests.cs`

**Interfaces:**
- Consumes: `Program.RunOnSta`、`DrawioOleObject.ApplyEditorResult`、`IPreviewConverter`、`OleStorage`。
- Produces:
  - `public sealed class EditorWindow`：`public void Open(DrawioOleObject owner)`、`public void Close()`、`public IntPtr Hwnd { get; }`、`public bool IsOpen { get; }`。
  - `public sealed class EmbedBridge`：`public void Attach(CoreWebView2 webview, Action<string,string,byte[]> onEditorSaved)`，参数依次为 `(xml, svg, png)`。

- [ ] **Step 1: 写 RunOnSta 自锁测试**

```csharp
// tests/EditorTests.cs
int before = Environment.CurrentManagedThreadId; // STA 线程
bool ran = false;
Program.RunOnSta(() => ran = true);
Assert(ran); // 若投递消息等待会超时
```

- [ ] **Step 2: 运行确认失败**

Run: `.\out\DrawioOleServer.Tests.exe editor`
Expected: 失败（当前 `RunOnSta` 未处理同线程）。

- [ ] **Step 3: 修正 RunOnSta 并实现 EditorWindow**

`RunOnSta` 开头加 `if (Thread.CurrentThread.ManagedThreadId == s_staThreadId) { action(); return; }`。
`EditorWindow.Open`：`Program.RunOnSta` 内注册窗口类 `DrawioOleEditor`，`CreateWindowEx(0x00CF0000 | WS_CLIPCHILDREN | WS_CLIPSIBLINGS, ...)`，`WM_PAINT` 用 `BeginPaint/EndPaint`，`WM_SIZE` 更新 `controller.Bounds`，`WM_CLOSE` 关闭 Controller 并销毁窗口；`ShowWindow` 后创建 WebView2 Environment/Controller 并设 `controller.IsVisible = true`；`SetVirtualHostNameToFolderMapping("drawio.ole.local", <out/webapp>, Allow)`；导航 `http://drawio.ole.local/index.html?embed=1&proto=json&spin=1&ui=atlas&saveAndExit=1`。

- [ ] **Step 4: 运行 editor 测试确认通过**

Run: `powershell -NoProfile -ExecutionPolicy Bypass -File build.ps1 -Target All; .\out\DrawioOleServer.Tests.exe editor`
Expected: `PASS editor`。

- [ ] **Step 5: 实现 EmbedBridge shim 与消息处理**

SHIM（经 `AddScriptToExecuteOnDocumentCreatedAsync` 注入）：

```javascript
(function(){
  var host = { postMessage: function(m){ if (window.chrome && window.chrome.webview) window.chrome.webview.postMessage(m); } };
  try { Object.defineProperty(window,'parent',{value:host}); Object.defineProperty(window,'opener',{value:host}); }
  catch(e) { window.parent = host; window.opener = host; }
  var origAdd = window.addEventListener;
  window.addEventListener = function(type, fn, opts){
    if (type === 'message' && typeof fn === 'function')
      return origAdd.call(window, type, function(e){
        if (typeof e.data === 'string' && e.data.indexOf('"action"') >= 0) {
          try { Object.defineProperty(e, 'source', { value: window.parent }); } catch(err){}
        }
        return fn.apply(this, arguments);
      }, opts);
    return origAdd.apply(window, arguments);
  };
  window.__oleHostSend = function(s){ window.postMessage(s, '*'); };
})();
```

`WebMessageReceived` 用 `JavaScriptSerializer` 解析：`init` → 发送 `{action:'load', xml, autosave:0, title:'diagram.drawio'}`；`save` → 记录 `xml` 与 `exit`，发送 `{action:'export', format:'svg', spinKey:'saving'}`；`export` 且 `format=='svg'` → 解码 `data`（`data:image/svg+xml;base64,...`），再发 `{action:'export', format:'png', scale:2}`；`export` 且 `format=='png'` → 回调 `onEditorSaved(xml, svg, png)`；`exit` → 关闭窗口。

- [ ] **Step 6: 接入 ApplyEditorResult 与回流**

`ApplyEditorResult(xml, svg, png)`：`Convert(svg, png, m_extent)` → 更新 `m_data`、标记 dirty → `m_advise.OnViewChange(1, -1)` + `m_site.SaveObject()`。

- [ ] **Step 7: 写 PPT 双击 + 预览刷新测试**

```powershell
# scripts/test-ppt-edit.ps1（在 PPT 中插入、Activate、等待独立窗口、保存 pptx）
$shape.OLEFormat.Activate()
Start-Sleep -Seconds 8
$pres.SaveAs("$PSScriptRoot\..\out\edited.pptx", 24)
# 断言 edited.pptx 中 media/image1.emf 字节不同于 Task 5 的 insert.pptx
```

- [ ] **Step 8: 运行端到端测试确认通过**

Run: `powershell -NoProfile -ExecutionPolicy Bypass -File scripts/test-ppt-edit.ps1`
Expected: 独立窗口出现且 draw.io 编辑器可见；`edited.pptx` 的 `image1.emf` 更新为 SVG.NET 真矢量 EMF（字节数与默认预览不同，且包含文字记录）；服务器日志无 EXCEPTION。

- [ ] **Step 9: 提交**

```bash
git add src/DrawioOleServer/EditorWindow.cs src/DrawioOleServer/EmbedBridge.cs src/DrawioOleServer/OleObject.cs tests/EditorTests.cs scripts/test-ppt-edit.ps1
git commit -m "feat: 独立编辑窗口、WebView2虚拟映射与embed协议保存回流"
```

---

### Task 7: IPersistFile 与剪贴板 OLE 粘贴

**Files:**
- Create: `src/DrawioOleServer/PersistFile.cs`
- Modify: `src/DrawioOleServer/OleObject.cs`（实现 `IPersistFile`、`GetClipboardData`）
- Test: `tests/PersistFileTests.cs`、`scripts/test-clipboard.ps1`

**Interfaces:**
- Consumes: `OleStorage`、`PreviewConverter`、`DrawioOleObject`。
- Produces: `public static class FileDiagramReader { public static string ReadDiagram(string path); }`，支持 `.drawio`/`.xml`（`<mxfile>`/`<mxGraphModel>`）与含 tEXt `drawio` 块的 `.png`；`DrawioOleObject` 实现 `IPersistFile`。

- [ ] **Step 1: 写失败测试**

```csharp
string xml = "<mxfile><diagram><mxGraphModel/></diagram></mxfile>";
File.WriteAllText("out/sample.drawio", xml);
Assert(FileDiagramReader.ReadDiagram("out/sample.drawio") == xml);
```

- [ ] **Step 2: 运行确认失败**

Run: `.\out\DrawioOleServer.Tests.exe file`
Expected: 失败。

- [ ] **Step 3: 实现 FileDiagramReader 与 IPersistFile**

XML 文件直接读取并校验根元素；PNG 用 `System.Drawing.Image.GetPropertyItem` 或扫描 tEXt chunk 键 `drawio`，取压缩 XML 并 `Graph.decompress`（Deflate/raw-inflate 解码）后返回；其余格式抛出 `ArgumentException`。`IPersistFile::Load` 调用 `FileDiagramReader` 并重建预览；`Save` 写出 `.drawio`；`GetCurFile` 返回当前路径。

- [ ] **Step 4: 运行测试确认通过**

Run: `powershell -NoProfile -ExecutionPolicy Bypass -File build.ps1 -Target All; .\out\DrawioOleServer.Tests.exe file`
Expected: `PASS file`。

- [ ] **Step 5: 实现 GetClipboardData 与 CF_EMBEDDEDOBJECT/CF_OBJECTDESCRIPTOR**

注册剪贴板格式 `CF_EMBEDDEDOBJECT`/`CF_OBJECTDESCRIPTOR`；`GetClipboardData` 通过 `OleSetClipboard` 暴露带 `IDataObject` 的嵌入对象；`IDataObject` 增加 `CF_UNICODETEXT` 返回 XML。`scripts/test-clipboard.ps1`：调用 `RegisterClipboardFormat("CF_EMBEDDEDOBJECT")` 与 `RegisterClipboardFormat("CF_OBJECTDESCRIPTOR")` 得到 id，向 `DrawioOleObject` 的 `IDataObject::QueryGetData` 传入对应 `FORMATETC` 断言返回 `S_OK`，并断言 `OleGetClipboard` 在 `OleSetClipboard` 后能取回同一对象。为 Word/PPT「由文件创建」提供 `IPersistFile` 入口后，用 `scripts/test-ppt.ps1` 追加 `FileName` 路径参数验证插入。

- [ ] **Step 6: 提交**

```bash
git add src/DrawioOleServer/PersistFile.cs src/DrawioOleServer/OleObject.cs tests/PersistFileTests.cs scripts/test-clipboard.ps1
git commit -m "feat: IPersistFile 从文件创建与剪贴板 OLE 支持"
```

---

### Task 8: 安装、错误处理、署名与全量验收

**Files:**
- Create: `scripts/install.ps1`
- Create: `NOTICE`
- Modify: `src/DrawioOleServer/Program.cs`（启动自检、异常日志、退出条件）
- Test: `scripts/acceptance.ps1`

**Interfaces:**
- Consumes: 全部前序任务。
- Produces: `scripts/install.ps1 [-Machine] [-Uninstall]` 复制 `out/` 到目标目录、注册 COM、校验依赖；`NOTICE` 含 Apache-2.0 与 MS-PL 许可说明；`scripts/acceptance.ps1` 串联全部测试。

- [ ] **Step 1: 写安装脚本与 NOTICE**

`install.ps1`：`-Machine` 决定 HKLM/HKCU；复制 `DrawioOleServer.exe`、6 个 vendor DLL、`webapp/`、`LICENSE`、`NOTICE` 到 `$env:ProgramFiles\DrawioOleServer`；调用 `register.ps1` 并校验；`-Uninstall` 反注册并删除目录。
`NOTICE`：列出 draw.io Desktop（Apache-2.0，JGraph Ltd / draw.io AG）、SVG.NET（MS-PL，Microsoft / vvvv Group / SVG.NET Contributors）、ExCSS、WebView2 运行时。

- [ ] **Step 2: 写启动自检与日志**

`Program.Main` 启动时调用 `PreviewSelfCheck.VerifyDependencies()`，捕获异常写 `EventLog`/临时日志并返回非零；检查 `out/webapp/index.html` 存在；检查 WebView2 运行时注册表 `HKLM\SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\{F3017226-...}` 存在，缺失时弹框提示但允许已保存文档预览显示。

- [ ] **Step 3: 写无服务器查看验证脚本与全量验收脚本**

`scripts/verify-no-server-view.ps1`：在 COM 未注册状态下打开 `out/edited.pptx`，断言文件可打开、幻灯片含 OLE 形状且 `ppt/media/image1.emf` 存在、形状预览非空；不调用任何激活。

```powershell
# scripts/acceptance.ps1
$steps = @('scripts/setup-dependencies.ps1','scripts/register.ps1','scripts/verify-registry.ps1')
foreach ($s in $steps) { & $s; if ($LASTEXITCODE -ne 0) { throw "FAIL $s" } }
& build.ps1 -Target All
foreach ($t in @('com','storage','preview','editor','file')) {
  & ".\out\DrawioOleServer.Tests.exe" $t; if ($LASTEXITCODE -ne 0) { throw "FAIL test $t" }
}
& scripts/test-ppt.ps1
& scripts/test-ppt-edit.ps1
# 卸载注册后打开 edited.pptx 验证 EMF 仍显示（无服务器查看）
& scripts/register.ps1 -Unregister
& scripts/verify-no-server-view.ps1
& scripts/register.ps1
Write-Host 'ACCEPTANCE PASS'
```

- [ ] **Step 4: 运行全量验收**

Run: `powershell -NoProfile -ExecutionPolicy Bypass -File scripts/acceptance.ps1`
Expected: 所有单元/COM/PPT 测试通过，无服务器查看验证通过，`ACCEPTANCE PASS`。

- [ ] **Step 5: Word UI 人工验证并记录结果**

在 Word 中「插入 → 对象 → Draw.io Diagram」、双击弹出编辑窗口、保存回流、缩放与版式检查；把实测结果与已知限制写入 `docs/acceptance-notes.md`。

- [ ] **Step 6: 提交**

```bash
git add scripts/install.ps1 scripts/acceptance.ps1 NOTICE docs/acceptance-notes.md src/DrawioOleServer/Program.cs
git commit -m "feat: 安装部署、启动自检、署名与全量验收"
```
