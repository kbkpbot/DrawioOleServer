# draw.io OLE 服务器 — 交接文档

> 面向接手本项目的智能体。目标是用最少时间理解现状、避免重踩已解决的坑、并能安全继续开发。
> 最后更新：2027-01-02。接手智能体请先读 `docs/AGENT-HANDOVER.md`（速启清单与操作红线），本文为详细技术手册。

## 1. 项目目标与当前状态

实现 Windows 进程外 OLE 本地服务器，使 draw.io 图形像 Visio 对象一样嵌入 Word / PowerPoint / WPS：

- 「插入 → 对象」可插入 `DrawioOle.Document`；「由文件创建」直接识别 `.drawio` 文件；
- 未激活态显示缓存的**真矢量 EMF 预览**，未安装本软件也能正常看图；
- 双击对象弹出**独立顶层 draw.io 编辑窗口**（离线、WebView2 + 内置 draw.io webapp），右上角 X 可关闭，关闭后再次双击可重新打开；
- 编辑保存后图 XML 与预览回流到文档中的 OLE 复合文档；文档可独立分发。

**当前状态（2027-01-02）：功能可用，Word / PowerPoint / Excel / WPS 插入、预览、缩放、激活、编辑保存回流均已实测通过（含 Word 连续两次双击编辑保存，见 §6 与验收记录）；已按 Windows SDK `oleidl.h`/`objidl.h` 完成两轮 COM 接口参数审核与整改（`docs/com-interface-audit.md`），并完成脚本/安装/临时文件清理审核。** 两轮审核整改（`aff5275`、`f424a30`）之后又完成了：Word `0xc0000374` 堆损坏根因修复（`IDataObject::GetCanonicalFormatEtc` 必须把 `ptd` 置 NULL 并返回 `DATA_S_SAMEFORMATETC=0x00040130`）、严格 COM 审核与边界测试（9 个套件 `ALL PASS`）、每用户/机器级双安装（HKCU 优先、HKCU 缺失回退 HKLM，rpcss 会缓存路径）、WebView2 GPU 沙箱兼容（`--disable-gpu-sandbox`，否则部分机器编辑器一片空白）。最新 `scripts/acceptance.ps1` 已重跑通过（`ACCEPTANCE PASS`，PowerPoint/WPS 端到端 + 离线流量实证 + 无服务器查看），Word 插入/激活冒烟通过。

## 2. 文件结构地图

| 路径 | 职责 |
| --- | --- |
| `docs/superpowers/specs/2026-12-30-ole-drawio-server-design.md` | 设计规格（权威需求来源） |
| `docs/superpowers/plans/2026-12-30-ole-drawio-server.md` | 8 任务实施计划 |
| `docs/acceptance-notes.md` | 各轮验收记录与已知限制 |
| `docs/com-interface-audit.md` | 对照 Microsoft Learn 官方接口的契约审核与整改记录 |
| `build.ps1` | Roslyn `csc.exe` 编译 Server 与 Tests，每次同步 vendor/webapp/fixtures 到 `out/`；cx `/win32icon:webapp\favicon.ico` |
| `scripts/setup-dependencies.ps1` | 从本机 draw.io Desktop `app.asar`（或环境变量 `DRAWIO_OLE_ASAR` 指定路径）解包 webapp 并打离线 CSP 补丁；下载 SVG.NET 等 NuGet DLL 到 `vendor/` |
| `scripts/register.ps1` / `verify-registry.ps1` | HKCU/HKLM 注册与默认 24 项严格校验（含 `.drawio` 关联、持久处理器 CLSID；`-UseCustomHandler` 时 27 项） |
| `scripts/install.ps1` | 每用户安装到 `%LOCALAPPDATA%\DrawioOleServer`（`-Machine` 装 Program Files），含许可文本与卸载 |
| `scripts/acceptance.ps1` | 全量验收入口 |
| `scripts/test-*.ps1` | 剪贴板/文件、PPT 插入、PPT 激活、真实文件、WPS 插入、SC_CLOSE 关闭、重开、真实鼠标点 X、无服务器查看 |
| `src/DrawioOleServer/Program.cs` | STA 启动、`CoRegisterClassObject`、`RunOnSta`/`PostSta`、`WaitPumped`、**周期自检 + 活动时间的空闲退出**、带 pid 与轮转的日志 |
| `src/DrawioOleServer/ComInterfaces.cs` | 全部 COM 接口（严格 SDK v-table 顺序）+ Win32 P/Invoke |
| `src/DrawioOleServer/ClassFactory.cs` | `IClassFactory`、活跃对象计数 |
| `src/DrawioOleServer/OleObject.cs` | `IOleObject`/`IPersistStorage`/`IPersistFile`/`IViewObject2`/`IDataObject`/就地接口最小桩、枚举器 |
| `src/DrawioOleServer/OleStorage.cs` | CFB 流读写（`DiagramXml`/`PreviewPng`/`PreviewEmf`/`Meta`）、压缩与 `UnwrapDiagramXml` |
| `src/DrawioOleServer/PersistFile.cs` | `.drawio`/`.xml`/xmlpng（`tEXt`/`zTXt` `drawio`/`mxGraphModel`/`mxfile`）解析 |
| `src/DrawioOleServer/PreviewConverter.cs` | SVG 预处理、SVG.NET→EMF、EMF→WMF 记录重放、`PngToEmf` 回退、依赖自检 |
| `src/DrawioOleServer/PreviewRenderer.cs` | **隐藏离屏 WebView2** 调内嵌 draw.io 导出官方 SVG（首次插入预览的主路径） |
| `src/DrawioOleServer/EditorWindow.cs` | 独立编辑窗口（静态 WndProc + `hWnd→实例` 映射、owned 顶层窗口、瞬时置顶、共享 WebView2 Environment、`OfflineWebView` 出网白名单） |
| `src/DrawioOleServer/EditorLanguage.cs` | Windows 显示语言到 draw.io 随包语言资源的映射（`lang=` URL 参数 + WebView2 `Language`） |
| `src/DrawioOleServer/EditorCanvas.cs` | 从 draw.io 内容 bounds/SVG 尺寸推导 OLE 自然尺寸（HIMETRIC）与等比居中适配 |
| `src/DrawioOleServer/EmbedBridge.cs` | `embed=1&proto=json` shim 与消息处理（init/load/save/export/exit） |
| `tests/*.cs` | 6+1 个测试套件：`ComContract`、`StorageTests`、`PreviewTests`、`EditorTests`、`PersistFileTests`、`ReopenTests`、`RealFileTests` |
| `LICENSE`、`LICENSE-MS-PL.txt`、`LICENSE-MIT.txt`、`NOTICE` | 项目许可与第三方许可/署名 |
| `scripts/_sample.ps1` / `verify-offline.ps1` | 确定性样本选择 / 离线配置与许可文件校验 |

## 3. 关键决策与不可破坏的约束

### 3.1 COM 注册（缺一不可）
- CLSID `{9C4A6E10-3B7D-4F25-8A91-2E6D5B8C0F13}`，ProgID `DrawioOle.Document`，持久处理器 `{2F1A9E40-8B31-4C7D-9E52-6A1B3C4D5E60}`。
- `InprocHandler32 = ole32.dll` **必须注册**：缺失时 `OleCreate`/Office 插入报 `REGDB_E_CLASSNOTREG`，而 `CoCreateInstance` 却成功，极难排查。
- `.drawio` 的 `PersistentHandler` + `PersistentAddinsRegistered\{89BCB740-6119-101A-BCB7-00DD010655AF}` 让 Office/WPS「由文件创建」调用我们的 `IPersistFile`；否则变成通用 `Package` 图标对象。
- `MiscStatus = 0`、`MiscStatus\1 = 655376`（按 `oleidl.h` 为 `OLEMISC_SETCLIENTSITEFIRST 0x20000 | OLEMISC_IGNOREACTIVATEWHENVISIBLE 0x80000 | OLEMISC_CANTLINKINSIDE 0x10`，不含 `OLEMISC_RECOMPOSEONRESIZE`；`Insertable` 是注册表键而非 OLEMISC 位），`Verb\0=&Edit`、`Verb\1=&Open`，`Insertable`、`DefaultIcon`（用 draw.io favicon），`AuxUserType\2/3`、`DefaultExtension`、Implemented Categories `{000C0118-...}`。**必须不设 `OLEMISC_RECOMPOSEONRESIZE (0x1)`**：Word 见此位会把 OLE 对象当作固定尺寸重绘，忽略 `InlineShape.Width/Height` 缩放；去掉后 Word 预览可自由缩放且 PowerPoint/WPS 不受影响（`scripts/test-word-resize.ps1` 回归）。
- 要进入 Office「插入 → 对象 → 新建」列表，须 HKLM 机器级注册，并在 **ProgID 直接子项** `DrawioOle.Document` 下注册 `Insertable`、`DocObject=0`、`protocol\StdFileEditing\server`/`verb\0`；仅 CLSID 子项不会列出。`install.ps1 -Machine` 支持 `-Dest` 指定任意盘符，`register.ps1` 支持 `-ExePath`。
- 设置注册表默认值必须用 `[Microsoft.Win32.Registry]::CurrentUser.CreateSubKey(...).SetValue('', ...)`；PowerShell `Set-ItemProperty -Name '(default)'` 在新键上会静默失败，`reg add` 解析引号和空值也有坑。

### 3.2 线程与窗口模型（反复踩坑区）
- OLE 调用落在 **MTA RPC 线程**；WebView2 与所有窗口操作必须在 **STA 主线程**，经 `Program.RunOnSta(Action)` 封送；`RunOnSta` 在已处于 STA 线程时直接执行，避免自锁。
- 窗口类 `DrawioOleEditor` 的 WndProc **必须是静态回调**，通过 `s_byHwnd` 把消息路由到对应 `EditorWindow` 实例。曾因把委托绑定到首个实例，导致关闭时删错 `s_windows` 映射、留下失效 `existing` 条目，第二次双击打不开。
- 编辑窗口是**容器拥有的顶层窗口**（owner 为 `DoVerb` 的 `hwndParent`，校验为可见顶层窗口，否则无 owner），加瞬时 `HWND_TOPMOST → HWND_NOTOPMOST` 与 `SetForegroundWindow`。**不要常驻 TOPMOST**（会压住 WPS 对话框导致 COM 卡死）。
- `WM_CLOSE` 交 `DefWindowProc` 处理；清理放在 `WM_DESTROY`：**绝不要在其中同步调用 `IOleClientSite::SaveObject()`**（反向重入 WPS UI 线程会死锁约 15 秒，X 看似无响应）。WebView2 Controller 用 `Program.PostSta` 异步释放，但 `WM_DESTROY` 只把待关 Controller 放进 `s_pendingClose` 队列；下一次 `EditorWindow.Create()` 在新建 Controller 前先 `DrainPendingControllers()` 同步排空，避免旧 Controller 尚未 Close 就创建新 Controller 导致 `0x80070578`（关闭后重开失败）。
- 任何初始化失败**只写日志、不弹 MessageBox**（弹窗会在 COM 激活与自动化测试中挂起进程）；`EditorWindow.Open` 失败时清理临时窗口并返回 `false`，`DoVerb` 返回 `E_FAIL`；`RunTests` 捕获套件异常并确保退出。
- WebView2 `AreDefaultScriptDialogsEnabled = false` 防止 `beforeunload` JS 对话框阻塞关闭；`IsVisible = true` 且窗口创建在 `ShowWindow` 之后（否则 Chromium 子窗口隐藏）。
- 每个服务器进程使用**独立的 WebView2 user-data 目录**（`drawio-ole-server-wv2-<pid>`）；共享目录会在新旧进程重叠时触发 Chromium profile 锁。启动与退出时 `Program.CleanupWebView2Temp()` 删除本进程目录及 owner pid 已退出的陈旧目录，避免 `%TEMP%` 堆积。
- `OfflineWebView.Configure()` 在两个 WebView2 实例（编辑窗口与隐藏预览）上注册 `WebResourceRequested` 白名单，仅放行 `drawio.ole.local` / `data:` / `blob:` / `about:` / `edge://`，其余请求一律返回 403；`setup-dependencies.ps1` 同时将 `index.html` 的 CSP 收紧为 `connect-src 'self'; img-src 'self' data:;`。解绑时调用 `OfflineWebView.Detach()` 与 `EmbedBridge.Dispose()`，并释放事件订阅与等待事件。

**静态状态与线程归属**

| 状态 | 所在类 | 访问线程 / 锁 | 职责 |
| --- | --- | --- | --- |
| `s_staPumpHwnd` / `s_staThreadId` | `Program` | STA 主线程创建，全局只读 | STA 消息泵与 `RunOnSta` 目标 |
| `s_lastActivityTicks` / `s_lockCount` / `s_quitTimer` | `Program` | 任意线程，`Interlocked` / `Volatile` | 30 秒空闲退出与创建期防退出锁 |
| `s_windows` / `s_byHwnd` | `EditorWindow` | STA 主线程，`lock` | owner→窗口、HWND→实例映射；静态 WndProc 路由 |
| `s_pendingClose` / `s_env` / `s_envLock` | `EditorWindow` | STA 主线程，`lock` | 待关闭 Controller 队列与进程内共享 WebView2 环境 |
| `s_ready` / `s_controller` / `s_bridge` | `PreviewRenderer` | STA 主线程 | 隐藏离屏 draw.io SVG 渲染器 |
| `m_advises` / `m_dataAdviseHolder` / `m_viewAdviseSink` | `AdviseHolders` / `OleObject` | 命中线程，`lock` | 三类 OLE 建议连接与异步通知 |
| `m_sync` 保护的对象状态 | `OleObject` | 任意线程，`lock (m_sync)` | XML、预览字节、extent、client site、dirty |

### 3.3 服务器 lifetime
- **单一 5 秒周期定时器轮询 + 30 秒空闲退出**（`Program.IdleExitMs`）：任何 OLE 入口调用 `NoteActivity()` 仅刷新 `s_lastActivityTicks`，不取消定时器；`CoInitialize` 后由 `InitStaPump()` 启动周期检查，无锁、无编辑窗口且空闲满 30 秒才退出；处理退出消息前二次校验 `ShouldQuitNow()` 消除竞态。
- 早期实现用一次性 `Timer`，`NoteActivity()` 会取消它，若最后一次活动来自 `GetData/Draw` 等入口且容器不调 `Close`，定时器不再重建而遗留孤儿进程；现改为周期轮询彻底消除该缺口。
- `RunOnSta` 的 `GCHandle` 与等待事件在 `PostMessage` 成功后由 STA 回调统一释放；主线程超时不得释放，避免队列消息访问已释放句柄。
- 不要退回依赖 `IOleObject::Close` 的引用计数——Office/WPS 关闭文档时通常不调用 `Close`，会导致服务器永不退出。

### 3.4 预览与格式（关键取舍）
- **OLE 通知遵循官方协议**（`AdviseHolders.cs`，参照 MSDN / Inside OLE 2 / DsoFramer）：`IOleObject::Advise` 与 `IDataObject::DAdvise` 使用托管建议持有器实现 `SendOnSave` / `SendOnClose` / `SendOnDataChange`（`SendOnDataChange` 先调 `IDataObject::GetData(CF_METAFILEPICT)` 再通知 sink，供默认 OLE 处理程序刷新 `\002OlePres000` 缓存）；`IViewObject2::SetAdvise` 记录单一视图 sink 发 `OnViewChange`。变更顺序：`SendOnDataChange → OnViewChange → IOleClientSite::SaveObject → SendOnSave → RequestNewObjectLayout`。**不要用 ole32 的 `CreateOleAdviseHolder`**：其 STA COM 对象在本地服务器 MTA RPC 线程上 QI 会失败（`E_NOINTERFACE`）。
- **预览唯一来源**：全部由 draw.io 导出官方 SVG（隐藏 `PreviewRenderer` 或编辑器 `save/export` 事件），再经 SVG.NET 转真矢量 EMF + WMF；已彻底移除自绘 `XmlToSvg` 与 `DefaultDiagramSvg` 回退，导出失败时保留原预览并记录日志。编辑窗口 `WM_DESTROY` 时调用 `ForceRefreshPreview()` 强制重生成预览。
- **SVG.NET 中文字体别名与 fallback 防护**：Windows GDI+ 对中文字体只暴露本地化名（如「微软雅黑」），而 draw.io SVG 用 `Microsoft YaHei`；SVG.NET 3.4.8 仅内置日文别名。`SvgNetPreviewConverter.RegisterLocalizedFonts()` 遍历 `FontFamily.Families`，按 `GetName(0x0409/0x0804)` 动态注册所有本机中英别名到 `SvgFontManager.LocalizedFamilyNames`，并补充常见 macOS/Linux CJK 别名映射；**只对未安装字体名添加 fallback 组**（SVG.NET `FindFont` 会按组内顺序取第一个已安装字体，若给已安装名建组会劫持如 `Times New Roman → Georgia` 的解析），映射 `Helvetica/Helvetica Neue/Liberation Sans/Nimbus Sans/Lucida Grande → Arial`、`Liberation Serif → Times New Roman`、`Liberation Mono → Courier New`。`PreprocessSvg` 随后调用 `NormalizeCjkFontFamilies`：对含 CJK 字符的 `<text>/<tspan>`，若字体列表首个可用族不是 CJK 字体（如 draw.io 默认 `Helvetica`/`Arial,Helvetica`），改写为列表中首个 CJK 族或默认 CJK fallback（`Microsoft YaHei` 等），避免 GDI 将中文回退到宋体并丢失粗体。`PromoteHtmlTextFormatting` 在删除 `<foreignObject>` 前解析其中的 `b/strong` 与内联 `font-weight`，若与同 `<switch>` 的 `<text>` 文本一致，则整段加粗设置 `font-weight="bold"`；局部加粗把普通文本保留为文本节点、加粗段包成 `<tspan font-weight="bold">` 并给 `<text>` 加 `xml:space="preserve"`，修复 draw.io 富文本加粗在预览中丢失及拆分后空格丢失（整格 `fontStyle=1` 由 draw.io 直接写在 `<text>` 上，不受影响）。
- **SVG vs EMF 视觉回归测试**：`DrawioOleServer.Tests.exe visual` 对 `fixtures/visual/*.drawio` 与 `fixtures/sample.drawio` 共 20 个夹具（含常见中文字体扩展 `text-cjk-extended`：微软雅黑 Light/UI、微软正黑体、新宋体、等线 Light、幼圆、隶书、华文字体与方正舒体/姚体），使用隐藏 WebView2/draw.io 经 `PreviewRenderer.RenderSvgAndPng` 导出官方 PNG 参考与 SVG，再经 `SvgNetPreviewConverter` 转 EMF 并用 `PlayEnhMetaFile` 按参考 PNG 尺寸回放；以像素差异率（`PixelTolerance=32`）与 11×11 高斯 SSIM 双指标判定，阈值集中在 `tests/VisualTests.cs` 的 `Cases`（校准规则：`diffRatio <= d + max(0.002, 0.04*d)`，`SSIM >= s - max(0.005, 0.01*s)`）。`scripts/test-visual.ps1` 是独立入口（纯 ASCII，300s watchdog，超时递归清理测试进程树，并按测试 PID 清理仅属于该次运行的 WebView2 进程/临时 profile），`scripts/acceptance.ps1` 在 `build.ps1` 后自动运行它作为门禁；`DrawioOleServer.Tests.exe all` 不包含 visual 套件。报告输出到 `out/visual-report/`（`summary.txt` + 每用例 `reference.png`/`emf.png`/`diff.png`/`compare.png`/`metrics.txt`），不纳入版本库。阈值调整需按实测基线留余量，并用字体别名/富文本加粗/自适应颜色负向验证确认门禁有效。
- **必须随包依赖**（缺一不可）：`Svg.dll` 3.4.8 (MS-PL)、`ExCSS.dll` 4.2.3、`System.Memory.dll` 4.0.1.2、`System.Runtime.CompilerServices.Unsafe.dll` 4.0.4.1、**`System.Numerics.Vectors.dll` 4.1.4.0**。缺 `System.Numerics.Vectors` 时 `SvgUnitConverter.Parse` 静默失败，带小数坐标的 `<rect>` 全变 0 导致填充丢失；`PreviewSelfCheck` 在启动时逐项校验。
- `PreprocessSvg` 移除 `<foreignObject>` 与末尾 `Text is not SVG` 的 `<switch>`，让 `<text>` 回退分支参与渲染；显式设置像素 `Width/Height/ViewBox`。
- `IDataObject` 同时提供 `CF_ENHMETAFILE`（真矢量 EMF）与 `CF_METAFILEPICT`（用 `EnumEnhMetaFile` + `PlayEnhMetaFileRecord` 将 EMF GDI 记录重放为经典 WMF）。**PowerPoint/WPS 保存刷新预览实际请求的是 cf=3 `CF_METAFILEPICT`**，只提供 cf=14 不会更新 `ppt/media/image*.emf`。
- 渲染/导出时校验 `FORMATETC.tymed` 与 `dwAspect`；`CF_UNICODETEXT` 需 `\0` 结尾。
- 进程退出用 `Native.ExitProcess(0)`（测试程序同理），避免 CLR 终结器释放 WebView2 RCW 时触发 `0xC0000409` fast-fail。

### 3.5 外部软件与文件关联
- 不依赖用户另装 Inkscape / Java / LibreOffice；draw.io Desktop CLI（`-x -f svg`）仅适合批处理，本机实测 1 秒但需 Electron 进程。
- 注意：draw.io Docker 镜像的「EMF conversion」是 **EMF → SVG**（VSDX 导入用），不是 SVG → EMF。
- **WPS 已知缺陷**：文件名含多个 `.`（如 `图1.15_模型火车控制系统.drawio`）时「由文件创建」报「无法创建对象，请确认对象已在系统注册表中注册」且不启动 COM；改名为 `图1-15_...drawio` 即可。PowerPoint 无此问题。

## 4. 常用命令

```powershell
# 一次准备 + 编译 + 注册（首次或更新依赖后）
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\setup-dependencies.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File build.ps1 -Target All
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\register.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\verify-registry.ps1

# 全量验收（含 PPT/WPS 插入、预览、重开、点 X、无服务器查看）
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\acceptance.ps1

# 单项单元测试
.\out\DrawioOleServer.Tests.exe all
.\out\DrawioOleServer.Tests.exe realfile "E:\path\to\diagram.drawio"

# 每用户安装 / 卸载（首次注册前备份 .drawio 原关联；卸载按备份精确恢复）
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\install.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\install.ps1 -Uninstall

# 带超时保护的单元测试（异常弹窗场景下不要直接运行 Tests.exe）
. .\scripts\_test-run.ps1
Invoke-TestSuite @('all')
```

构建环境：Windows、VS 2022 Community（Roslyn `csc.exe`）、.NET Framework 4.8 运行时（4.7.2 引用程序集）、Windows SDK 10.0.26100、WebView2 Evergreen Runtime。**所有 `.ps1` 必须纯 ASCII**（Windows PowerShell 5.1 以 ANSI 读取无 BOM UTF-8，中文注释会吞掉下一行赋值）。

2026-12-31 审核整改要点：
- `setup-dependencies.ps1` 解包后自动把 `webapp/js/PreConfig.js` 的 `EXPORT_URL`/`PLANT_URL` 置 `null`、收紧 `index.html` CSP，并对 5 个 NuGet DLL 做固定 SHA256 校验；`scripts/verify-offline.ps1` 校验 PreConfig、CSP、WebView2 拦截代码与许可文件，已纳入全量验收。
- `register.ps1` 首次注册前把 `.drawio` 原关联备份到 `%LOCALAPPDATA%\DrawioOleServerAssoc\drawio-assoc-user.json`（`-Machine` 使用 `%ProgramData%\DrawioOleServerAssoc\drawio-assoc-machine.json`，并兼容旧版 `%LOCALAPPDATA%` machine 备份），反注册/卸载按备份恢复，不再删除整个 `.drawio` 键；`install.ps1` 复用 `register.ps1`，消除重复注册表逻辑；`acceptance.ps1` 用 `try/finally` 恢复验收前的注册状态。
- 服务端日志改到 `%LOCALAPPDATA%\DrawioOleServer\drawio-ole-server.log`，行首含 `[pid:tid]`、2 MB 轮转、进程内锁 + 跨进程命名 Mutex `Local\DrawioOleServerLog`；`test-ppt-edit.ps1` 仅校验本次新增且匹配本次存活 pid 的日志，避免旧日志假阳性。
- `scripts/_test-run.ps1` 的 `Invoke-TestSuite` 使用 .NET `Process` 可靠读取退出码，180 秒超时后强杀 Tests.exe 与新启动的服务器进程，并同时校验 `ALL PASS`；`test-clipboard.ps1` 与 `acceptance.ps1` 均改走该辅助函数。
- `scripts/_sample.ps1` 统一优选文件名仅含一个点的 `.drawio` 样本（规避 WPS 多点号文件名缺陷）；多项验收脚本去掉硬编码仓库路径并补齐弱断言。

## 5. 验收基线

- 2026-12-30 整改前基线（`scripts/acceptance.ps1` → `ACCEPTANCE PASS`）：
  - 6 个单元测试套件 + `RealFileTests`（隐藏渲染与编辑器导出一致性、重开只读存储、SIMD 依赖、CF_METAFILEPICT、xmlpng）
  - PowerPoint / WPS 插入真实文件（`p15_01_ABS刹车系统.drawio`、`图1.15_模型火车控制系统.drawio`）显示完整矢量图
  - `OLEIVERB_SHOW` 不弹窗，`SC_CLOSE` 与真实鼠标点 X 关闭编辑器，关闭后二次双击重开
  - 反注册后可打开已保存 pptx 且 OLE 形状与 EMF 正常
- 关键提交：`977f3bd`（隐藏渲染）、`58bf5f8`（预览图层/圆角/图标/关闭）、`bb65ee0`（静态 WndProc/延迟退出/独立 profile/owned 窗口）、`17e40a2`（基于活动时间的空闲退出）、`8372747`（首版智能体交接文档）、`aff5275`（首轮审核整改）、`f424a30`（第二轮全面修复与资源/内存泄露加固）。
- 2026-12-31 审核整改：周期空闲退出定时器、`RunOnSta` 句柄竞态、`.drawio` 关联备份恢复、离线 URL 置空与依赖哈希、日志与验收可信度、COM `Advise`/`Clone`/`Draw` 规范、MIT 许可全文、WebView2 Controller 排空与无弹窗错误处理；已完成编译与 `DrawioOleServer.Tests.exe all` 全套件（`ALL PASS`），全量 Office/WPS 验收与 Word 人工验证仍待执行。
- 2026-12-31 第二轮审核整改（`aff5275` 之后）：WebView2 出网白名单与严格 CSP、WebView2 user-data 目录清理、`build.ps1` 每次同步 `out/webapp`、编辑器创建期锁与同步 `WM_CLOSE`、`Ensure`/`Open` 失败路径清理、`register.ps1` 关联备份刷新、COM 引用与 GDI/HGLOBAL 异常释放、跨进程日志 Mutex、`OleStorage` 损坏 ticks 校验、`XmlToSvg` 属性转义与 viewBox 原点保留、回归测试补齐；全套件 `ALL PASS`，`verify-offline.ps1` 通过，反注册关联刷新与恢复验证通过。
- 2026-12-31 编辑器关闭保护：`EditorWindow.InstanceWndProc` 拦截 `WM_CLOSE`，通过 `EmbedBridge` 注入的闭包钩子 `__oleQueryModified` **异步**（`ExecuteScriptAsync`，不在 `WM_CLOSE` 中泵消息以免与容器产生跨套间死锁）查询 `editor.modified`；已修改时按系统语言弹「是/否/取消」确认框（`EditorLanguage.ClosePrompt()` 精确覆盖 32 种主要语言，其余回退英文，按钮由 Windows 本地化），「是」调用 `__oleSaveAndExit` 走既有保存回流再延迟关闭，「否」丢弃修改，「取消」保持编辑器打开；未修改时立即关闭。`scripts/test-close-prompt.ps1` 覆盖三种选择并纳入验收；全套件 `ALL PASS`、`ACCEPTANCE PASS`。

- 2027-01-01 编辑器窗口自适应屏幕：`EditorWindow.Create` 按 `SystemInformation.WorkingArea`（进程已 DPI 感知，返回物理像素）居中取 72%×78% 工作区大小并用 `GetClientRect` 设置 WebView2 边界，避免固定 1100×720 在 200% 缩放下过小；`test-close-prompt.ps1` 拆分为三个独立子进程用例消除 COM 实例复用抖动，MessageBox 改为枚举子 Button 直接点击。
- 2026-12-31 Word 兼容性排查：`DrawioOleObject` 构造不再同步初始化 WebView2/预览，改为首次 `GetData` / `IViewObject::Draw` / `IPersistStorage::Save` 时懒加载（`EnsurePreview`），显著缩短 `IClassFactory::CreateInstance` 耗时；`IOleObject::GetMoniker` 按规范返回 `S_OK`+NULL / `MK_E_UNAVAILABLE`；修正 `OLEMISC_SIMPLEFRAME` 常量与 `GetMiscStatus`；`ADVF_PRIMEFIRST` 数据通知改由 STA 异步投递避免 RPC 栈重入。Word 激活限制见第 6 节。

- 2027-01-01 官方接口契约审核：`IOleObject::GetClipboardData` 必须返回 `IDataObject*`（非 `IUnknown*`）；`IPersistFile::GetCurFile` 无文件时返回 `S_FALSE` + `"*.drawio"`，`SaveCompleted` 绑定新文件、`Save(NULL, TRUE)` 写当前文件；`IPersistStorage` 须维护 Normal/NoScribble/HandsOff 状态，`SaveStorageNow` 只在 Normal 写；窗口化对象的 `IViewObject::Draw` 不接受 NULL bounds/DC（`E_INVALIDARG`），`Unfreeze` 在未冻结时返回 `OLE_E_NOCONNECTION`；`IEnum*::Next` 须校验空指针。详见 `docs/com-interface-audit.md`。
- 2027-01-01 Word 编辑保存回流修复：保存容器传入的 `IStorage`（`SetStorage`/`SaveStorageNow`），编辑结果先写入复合流再调用 `IOleClientSite::SaveObject`，使 Word 正常执行 `IPersistStorage::Save` 与缓存刷新；补齐 `OnShowWindow(TRUE/FALSE)`（先 SaveObject 后 hide）、`NotifyChanged` 的 `RPC_E_CALL_REJECTED` 重试、`SetHostNames` 与 `IPersistStorage` 日志。删除图形 + 保存后 `.docx` 内 EMF 更新为 128 B、OLE bin 4608 B 且无「无法撤消」弹窗。
- 2027-01-02 Word 连续两次双击激活保存修复：根因是编辑窗口关闭后服务器发送的 `OnShowWindow(false)` 与/或 `SendOnClose` 会让 Word 在下一次双击激活前先调用 `IPersistStorage::HandsOffStorage` + `SaveCompleted(NULL)` 并走重载路径；随后 `IOleClientSite::SaveObject` 只回 `SaveCompleted(NULL)`、不调用 `IPersistStorage::Save`，Word 保存文档时把 `word/embeddings/oleObject*.bin` 写成 0 字节。修复：对 Word 容器跳过这两项通知（后续补充 `IsWordContainer()` 分支，非 Word 容器仍按 MSDN 发送，见下条）；容器主动 `IOleObject::Close` 时仍通过 `HideIfShown()` 发送 `OnShowWindow(false)`。新增 `scripts/test-word-reactivate.ps1`（fixture `fixtures/word-reactivate.docx`）验证第一次、第二次双击编辑后保存均更新 `oleObject1.bin` 内 XML 且非空。自定义 in-process handler 实验仍保持默认不启用。
- 2027-01-02 WPS 编辑保存退出后预览灰色/仍处编辑态修复：`41790b8` 移除 `OnShowWindow(false)`/`SendOnClose` 后，WPS 演示（`KWPP`，已验证）编辑保存退出仍保持激活占位状态（幻灯片上对象显示灰色斜纹占位框），直到后续 `DoVerb(-3)`/`Close` 才退出；WPS 文字仅在既有无服务器/插入保存脚本中验证，未单独断言编辑退出预览路径。根因是 WPS 依赖 `IOleClientSite::OnShowWindow(false)` + `IAdviseSink::OnClose` 退出编辑态并重绘缓存预览。修复：`IsWordContainer()` 为真时不发送，非 Word 容器 `NotifyChanged` 末尾 `HideIfShown()` 发送 `OnShowWindow(false)`，`OnEditorClosed()` 在未经过 `NotifyChanged` 的关闭路径也先 `HideIfShown()` 再发送 `m_oleAdviseHolder.SendOnClose()`。新增 `scripts/test-wps-edit-preview.ps1`（覆盖保存退出与无保存关闭两条路径）并纳入验收；后续发布前审核又同步 `m_lastPreviewXml` 避免未修改关闭误触发 `NotifyChanged`，并让非 Word 关闭通知在 `WM_CLOSE` 销毁窗口前同步完成，避免 WPS 立即二次 `Activate()` 与 STA 通知重入导致 `DoVerb` 超时；验收每步后清理测试 OLE/WebView2 进程；全量验收结果见 `docs/acceptance-notes.md`，Word 连续两次双击与 9 套件仍通过。
- 2027-01-02 代码审核与接口参数整改：按 Windows SDK 更正 `IViewObject::Draw` 尾参数 `UIntPtr`、`IStream::Seek/CopyTo` 输出 `ulong`、`IOleInPlaceSite::GetWindowContext` `ref`/`Scroll(SIZE)`、`GetMoniker` 精确判断、`DoVerb` 异常边界与 `MiscStatus` 位名称（数值 655376 不变）；删除未使用结构体/接口/常量与调试日志；修复 `install.ps1` Release ZIP 布局、`verify-content-fit.ps1` 语法、`test-word-edit.ps1` 硬编码路径、注册表残留/校验项、机器级备份路径与 `fixtures/sample.drawio` 回退；清理 `.workbuddy/tmp`、`.superpowers/sdd`、`%TEMP%` 诊断文件与 `out/` 测试临时产物。详见 `docs/acceptance-notes.md` 与 `docs/com-interface-audit.md` §3.1；9 套件 `ALL PASS`、`acceptance.ps1` → `ACCEPTANCE PASS`（479 秒）。
- 2027-01-01 Word 插入崩溃根因：Word `InlineShapes.AddOLEObject` 时服务器 `0xc0000374`（HEAP_CORRUPTION），`cdb`/dbgeng 栈为 `ntdll!RtlFreeHeap ← rpcrt4!NdrOleFree ← NdrMesSimpleTypeEncodeAll ← NdrStubCall3 ← combase!CStdStubBuffer_Invoke`（无 CLR 帧）。原因是 `GetCanonicalFormatEtc` 把入参非空 `ptd`（调用方拥有、仅调用期有效）原样回传并返回了错误的 `0x00040170`；修复为 `o.ptd = NULL` + `DATA_S_SAMEFORMATETC=0x00040130` 后 Word 插入成功。同轮严格审核（对照 MS Learn / SDK 头文件）修正：`PAINTSTRUCT.rgbReserved` 缺 `ByValArray(32)`（托管 48 vs 原生 72 字节，`BeginPaint` 越界写）、`DV_E_DVASPECT=0x8004006B`（旧值 0x80040066 是 `DV_E_STGMEDIUM`）、`DataAdviseHolder` 清零存储的 `ptd` 并在 `SendOne` `finally` 中 `ReleaseStgMedium`、`IEnumFORMATETC/Next` 与 `IViewObject2/GetAdvise` 允许 NULL 输出指针、`Close` 把 0/1/2 当枚举而非位掩码、枚举项 `lindex=-1`、`GetExtent`/`GetMiscStatus` 校验 aspect、`SetAdvise` 校验并保留 `ADVF_ONLYONCE`、类工厂静态强引用。新增 `BoundaryTests`（纯逻辑边界）与 `ComBoundaryTests`（进程内 COM 边界），`ComContract` 扩展跨进程边界断言；`build.ps1` 默认 `/debug:full /optimize-` 生成 PDB（`-Release` 关闭）。
- 2027-01-01 安装与激活路径：HKCU 每用户注册存在时优先于 HKLM（实测 HKCU 指向 `%LOCALAPPDATA%`、HKLM 指向 `Program Files` 时激活启动 `%LOCALAPPDATA%`），HKCU 缺失时回退到 HKLM；rpcss 会缓存 CLSID→`LocalServer32` 路径，改写注册表后可能仍启动旧 exe，删除 HKCU CLSID 键或重启后重新解析。`install.ps1` 每用户安装检测到 HKLM 注册会警告；更新代码后建议三处副本（`out`、`%LOCALAPPDATA%`、`Program Files`）保持同一构建哈希。
- 2027-01-01 WebView2 GPU 沙箱：编辑器窗口空白 / 预览 15 秒超时，`Crashpad\reports\*.dmp` 异常码 `0x80000003`（`msedge.dll` 主动 `int 3`），`chrome_debug.log` 为 `GPU process exited unexpectedly: exit_code=-1073741790`（`0xC0000022`）9 次后 `FATAL: GPU process isn't usable`。`--disable-gpu` 无效，仅 `--disable-gpu-sandbox`（采用）或 `--no-sandbox`（更宽松，仅用于对照）有效；`EditorWindow.SharedEnvironment` 现在默认带 `--disable-gpu-sandbox`，并支持 `DRAWIO_OLE_BROWSER_ARGS` 覆盖全部附件参数、`DRAWIO_OLE_DIAG=1` + `--enable-logging --v=1` 产出浏览器日志。修复后 `EditorTests` 与 9 套件 `all` 均 `ALL PASS`。

## 6. 已知限制与待办

1. **Word 激活/编辑（2027-01-01 已修复；以下为修复前记录）**：含本对象 OLE 二进制与 EMF 缓存的 `.docx` 可在 Word 中正常打开并显示清晰矢量预览（已实测）；但 Word 的 `InlineShapes.AddOLEObject` 与 `OLEFormat.Activate()` 均报「用于创建此对象的程序是 DrawioOle……尚未安装或无响应」。服务端日志显示 `CoRegisterClassObject=0`、`IOleObject.Advise`、`IDataObject.GetData(CF_ENHMETAFILE)`、`DAdvise` 均成功，但 Word 随后循环重试 `IClassFactory::CreateInstance` 约 50 次并超时，始终不调用 `DoVerb`；内置 `Excel.Sheet` 插入在同一环境可成功。推断是 .NET COM 可访问包装（CCW）默认敏捷/自由线程，OLE 调用运行在 MTA RPC 线程而非 STA，未满足 Word 对 OLE 本地服务器 STA 套间亲和的激活握手要求。彻底修复需让 COM 对象严格 STA 亲和（自定义 `IMarshal` 或原生 STA 代理，并在跨套间回调时保持消息泵），属于较大架构改造；当前 PowerPoint/WPS 全流程可用。另：Office「插入 → 对象 → 新建」列表框按 MSDN `OleUIInsertObject` / `Protocol\StdFileEditing` 规则枚举 **ProgID 直接子项**下的 `Insertable` 与 `protocol\StdFileEditing\server`（而非仅 CLSID 子项）；`register.ps1` 已补齐 `DrawioOle.Document\Insertable`、`DocObject`、`protocol\StdFileEditing\server/verb\0` 以及 CLSID 的 `AuxUserType`、`DefaultExtension`、`Implemented Categories`、`OLEMISC_INSERTABLE`。以管理员执行 `scripts\install.ps1 -Machine` 注册到 HKLM 后可在列表中显示；「由文件创建」与 COM ProgID 在 HKCU 下即可用。2027-01-01 实测：机器级安装后 PowerPoint「插入 → 对象 → 新建」列表出现 Draw.io Diagram，选中确定后服务端启动、插入默认矢量对象并保存为 `ppt/embeddings/oleObject1.bin` (13312 B) + `ppt/media/image1.emf` (4412 B)。
2. **Word COM 自动化激活动词（已解决）**：`OLEFormat.Activate()` = `wdOLEVerbPrimary (0)` 会使 Word 进入就地激活态，与独立窗口的 EXE 本地服务器不匹配，导致 `SaveAs2` 间歇挂起。自动化应改用 `DoVerb(-2)`（`wdOLEVerbOpen`）、`Options.SaveInterval = 0`、显式 `[string]` 路径，且保存退出后不要调用 `DoVerb(-3)`（`wdOLEVerbHide`）。`scripts/test-word-edit.ps1` 已稳定连跑 3 次并纳入 `scripts/acceptance.ps1`，详见 `docs/acceptance-notes.md`。
2. **WMF 回退保真**：`CF_METAFILEPICT` 由 EMF GDI 记录重放生成，EMF+ 专有记录不进入 WMF；复杂渐变/阴影在旧版 WMF 消费者中可能简化。真矢量 EMF (`CF_ENHMETAFILE`) 不受影响。
3. **32 位 Office**：目前仅 x64；如需支持需增编 x86 并按 Office 位数安装。
4. **安装包与签名**：目前是脚本部署，无 MSI/签名；如需企业分发需补。
5. **高 DPI（>100%）缓存预览留白**：PowerPoint 把 96-DPI `CF_METAFILEPICT` 转成缓存 EMF 时按系统 DPI 放大画布但不放大 WMF 记录，200% 缩放下图形约占一半；100% 缩放实测（System DPI=96）形状 571.2×498.1 pt、EMF 740×644 px 完全贴合内容（`scripts/verify-content-fit.ps1`）。
6. **临时 profile 目录**：启动与退出时清理本进程及 owner pid 已退出的 `%TEMP%\drawio-ole-server-wv2-<pid>`；若 Chromium 后台进程仍占用文件，会在下次启动时再次尝试清理。
7. **延迟的 Minor 项**（见 `docs/acceptance-notes.md`）：PreviewTests 未校验字形记录、WMF 回退保真、32 位 Office 与安装包/签名。初始 Bounds 用外窗尺寸已改为 `GetClientRect` 精确设置，前述日志路径、重复 OK 行、`Serialize` 写 `UtcNow`、注册脚本重复逻辑均已在整改中修复。

## 7. 接手建议

- 先读 `docs/AGENT-HANDOVER.md`（速启清单与红线），再读 `docs/superpowers/specs/2026-12-30-ole-drawio-server-design.md` 与本文第 3 节，然后按 `Program.cs → OleObject.cs → EditorWindow.cs → EmbedBridge.cs → PreviewRenderer.cs` 顺序看代码。
- 任何涉及窗口/WndProc、OLE 注册、退出条件、预览格式的改动，都必须跑 `scripts/acceptance.ps1` 全量验收，尤其是 `test-reopen-editor*.ps1` 与 `test-x-click.ps1`。
- 若需提高预览性能：可复用已缓存的 `PreviewRenderer` 实例，当前每次 `RebuildPreview` 通过 `RequestInitialLoad + ExportSvg` 复用同一个隐藏 WebView2，单次约 0.1–0.3 秒。
