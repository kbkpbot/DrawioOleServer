# 接手智能体速启清单 — draw.io OLE 服务器

> 面向接手本项目的智能体。目标是先建立正确的操作边界，再动手改代码。
> 详细技术原理、踩坑史与决策依据见 `docs/HANDOVER.md`；需求权威来源见 `docs/superpowers/specs/2026-12-30-ole-drawio-server-design.md`。
> 最后更新：2026-12-31，基线提交 `9cfca5a`。

## 1. 一分钟概览

项目在 `<repo>`，是 Windows 进程外 OLE 本地服务器（C# / .NET Framework 4.8 / x64，WebView2 + 解包的 draw.io webapp 24.2.5），让 draw.io 图形像 Visio 对象一样嵌入 Word / PowerPoint / WPS：未激活态显示缓存的真矢量 EMF 预览，双击弹出独立离线编辑窗口，保存后 XML 与预览回流到 OLE 复合文档。

当前仓库状态：

- HEAD `9cfca5a`，工作树干净，`git remote -v` 为空（历史上仅 commit、不 push）。
- 最近提交：`aff5275`（首轮审核整改）、`f424a30`（第二轮全面修复与资源/内存泄露加固）、`906443a`（离线 CSP 正则修复 + 离线流量实证 + 验收稳定性加固）。
- `vendor/`、`webapp/`、`out/`、`*.drawio`、`*.pptx`、`.workbuddy/` 均在 `.gitignore` 中，由脚本生成或用户放置，**不要提交**。
- **验证边界**：完整 `scripts/acceptance.ps1` 已通过（`ACCEPTANCE PASS`，含 PowerPoint/WPS 集成、关闭重开、真实点 X、无服务器查看、Chromium net-log 离线流量实证）；`DrawioOleServer.Tests.exe all` 六个套件 `ALL PASS`；`verify-offline.ps1` 通过；`.drawio` 关联备份/恢复实测通过。**Word UI「插入 → 对象 → 双击 → 保存回流」仍需人工验证**。

## 2. 接手后的阅读顺序

1. 本文（操作边界与红线）
2. `docs/HANDOVER.md` §3（不可破坏的约束）与 §6（已知限制）
3. `docs/acceptance-notes.md`（验收记录与已知限制）
4. 代码按依赖顺序：`Program.cs` → `ComInterfaces.cs` → `ClassFactory.cs` → `OleObject.cs` → `OleStorage.cs` → `PersistFile.cs` → `EditorLanguage.cs` → `EditorWindow.cs` → `EmbedBridge.cs` → `PreviewRenderer.cs` → `PreviewConverter.cs`
5. 编辑回流验证：`tests/EditPropagationTests.cs`（`editprop` 套件）与 `scripts/test-editor-edit-propagation.ps1`

## 3. 不可破坏的约束（红线）

### 3.1 COM 注册与文件关联
- CLSID `{9C4A6E10-3B7D-4F25-8A91-2E6D5B8C0F13}`、ProgID `DrawioOle.Document`、持久处理器 `{2F1A9E40-8B31-4C7D-9E52-6A1B3C4D5E60}`。
- `InprocHandler32 = ole32.dll` 必须注册；缺失时 `OleCreate`/Office 插入报 `REGDB_E_CLASSNOTREG`，但 `CoCreateInstance` 仍成功，极难排查。
- `.drawio` 的 `PersistentHandler` + `PersistentAddinsRegistered\{89BCB740-6119-101A-BCB7-00DD010655AF}` 让 Office/WPS「由文件创建」走 `IPersistFile`。
- 写注册表默认值必须用 `[Microsoft.Win32.Registry]::CurrentUser.CreateSubKey(...).SetValue('', ...)`；`Set-ItemProperty -Name '(default)'` 在新键上静默失败。
- `register.ps1` 首次注册前备份 `.drawio` 原关联到 `%LOCALAPPDATA%\DrawioOleServerAssoc\`，用户改动关联后刷新备份，反注册按备份精确恢复。**禁止直接 `Remove-Item "$base\.drawio" -Recurse`**，那会删除用户原有 draw.io Desktop 关联。

### 3.2 线程、窗口与生命周期
- OLE 调用落在 MTA RPC 线程；WebView2 与窗口操作必须在 STA 主线程，经 `Program.RunOnSta(Action)` 封送；已在 STA 线程时直接执行避免自锁。
- 窗口类 `DrawioOleEditor` 的 WndProc **必须是静态回调** + `s_byHwnd` 路由；曾因委托绑定首个实例导致关闭后第二次双击打不开。
- `WM_CLOSE` 交 `DefWindowProc`，清理在 `WM_DESTROY`；**绝不要在其中同步调用 `IOleClientSite::SaveObject()`**（反向重入 WPS UI 线程死锁约 15 秒）。WebView2 Controller 进 `s_pendingClose` 队列，下次 `Create()` 前 `DrainPendingControllers()` 同步排空，否则新建 Controller 报 `0x80070578`。
- 编辑窗口是容器拥有的顶层窗口（owner 取 `DoVerb` 的 `hwndParent`，校验可见顶层），瞬时 `HWND_TOPMOST → HWND_NOTOPMOST`，**不要常驻 TOPMOST**。
- 任何初始化失败**只写日志、不弹 MessageBox**；弹窗会在 COM 激活与自动化测试中挂起进程。`EditorWindow.Open` 失败清理临时窗口并返回 `false`，`DoVerb` 返回 `E_FAIL`。
- 空闲退出为单一 5 秒周期定时器 + 30 秒空闲（`Program.IdleExitMs`）；`NoteActivity()` 只刷新时间戳，**不得取消定时器**（否则最后一次活动来自 `GetData/Draw` 时定时器不重建，遗留孤儿进程）。`EditorWindow.Open` 创建期用 `AddLock(true)` 防止慢初始化被误判退出。
- `RunOnSta` 的 `GCHandle` 与等待事件在 `PostMessage` 成功后由 STA 回调释放；超时调用方不得释放，避免队列消息访问已释放句柄。
- 进程退出用 `Native.ExitProcess(0)`，避免 CLR 终结器释放 WebView2 RCW 时触发 `0xC0000409` fast-fail。

### 3.3 离线合规（三层防线，缺一不可）
1. `OfflineWebView.Configure()` 在编辑窗口与隐藏预览两个 WebView2 上注册 `WebResourceRequested`，仅放行 `drawio.ole.local` / `data:` / `blob:` / `about:` / `edge://`，其余返回 403。
2. `setup-dependencies.ps1` 解包后把 `webapp/js/PreConfig.js` 的 `EXPORT_URL`/`PLANT_URL` 置 `null`、`sync=manual`，并把 `index.html` CSP 收紧为 `connect-src 'self'; img-src 'self' data:;`；`build.ps1` 每次同步 `out/webapp`。
3. `scripts/verify-offline.ps1` 校验上述配置与许可文件，已纳入全量验收。
- 仅改 `PreConfig.js` 不足以离线：draw.io 仍会请求 Google Fonts、sketch 字体、外部图片。任何放宽 CSP 或拦截白名单的改动都需要重新抓包验证。

### 3.4 预览与依赖
- 预览唯一来源是 draw.io 导出官方 SVG（隐藏 `PreviewRenderer` 或编辑器 `save/export`），再经 SVG.NET 转真矢量 EMF + WMF；自绘 `XmlToSvg` 已删除，导出失败时保留原预览；编辑器 `WM_DESTROY` 时 `ForceRefreshPreview()` 强制重生成。SVG.NET 3.4.8 中文粗体失真由 `RegisterLocalizedFonts()` 动态注册本机中英字体别名解决（勿用描边合成粗体）。
- OLE 通知严格按 MSDN / DsoFramer 协议（\AdviseHolders.cs\）：\SendOnDataChange\（内部调用 \GetData(CF_METAFILEPICT)\ 供默认处理程序刷新缓存）→ \OnViewChange\ → \SaveObject\ → \SendOnSave\ → \RequestNewObjectLayout\；勿用 \CreateOleAdviseHolder\（STA 对象在 MTA RPC 线程 QI 失败）。
- 随包依赖缺一不可：`Svg.dll` 3.4.8 (MS-PL)、`ExCSS.dll` 4.2.3、`System.Memory.dll` 4.0.1.2、`System.Runtime.CompilerServices.Unsafe.dll` 4.0.4.1、`System.Numerics.Vectors.dll` 4.1.4.0。缺 `System.Numerics.Vectors` 时 `SvgUnitConverter.Parse` 静默失败，带小数坐标的 `<rect>` 全变 0 导致填充丢失；`PreviewSelfCheck` 启动自检。
- `IDataObject` 同时提供 `CF_ENHMETAFILE`（真矢量 EMF）与 `CF_METAFILEPICT`（EMF GDI 记录重放为 WMF）；PowerPoint/WPS 保存刷新预览实际请求 `CF_METAFILEPICT`，只给 cf=14 不会更新 `ppt/media/image*.emf`。
- 每个服务器进程独立 WebView2 user-data 目录 `%TEMP%\drawio-ole-server-wv2-<pid>`；启动与退出时 `Program.CleanupWebView2Temp()` 清理本进程及 owner pid 已退出的陈旧目录。

### 3.5 资源与内存防线
改动涉及以下路径时务必保持释放配对：`OfflineWebView.Detach()` + `EmbedBridge.Dispose()` 解绑事件与释放 3 个 `ManualResetEventSlim`；`QueueControllerClose` 排空 Controller；`OleObject.SetSite`/`Unadvise`/`MarkClosed` 释放 COM 引用；`PreviewConverter.CreateEmfBytes`/`EmfToWmf`/`BuildMetafilePict` 与 `OleObject.AllocGlobal` 在异常路径释放 HDC/HEMF/HGLOBAL；`Log` 使用进程内锁 + 跨进程命名 Mutex `Local\DrawioOleServerLog` 与 2 MB 轮转；`BuildClipboardStorageBytes` finally 删临时文件；`scripts/_test-run.ps1` 超时后清理 Tests.exe 及新启动的服务器进程。

### 3.6 工程与脚本约束
- **所有 `.ps1` 与 `build.ps1` 必须纯 ASCII**：Windows PowerShell 5.1 以 ANSI 读取无 BOM UTF-8，中文注释会吞掉下一行赋值。提交前用 `LC_ALL=C grep -qP '[^\x00-\x7F]'` 检查。
- 测试统一走 `scripts/_test-run.ps1` 的 `Invoke-TestSuite`（180 秒超时 + 退出码与 `ALL PASS` 双重校验）；直接 `DrawioOleServer.Tests.exe all` 在异常弹窗场景下可能挂起。
- 提交信息含中文时，用 Write 工具写 UTF-8 无 BOM 临时文件，再经 Git Bash `git commit -F <file>`；不要在 PowerShell 用 `git commit -m` 传中文（会落 GBK 乱码）。

## 4. 操作安全矩阵

| 脚本 | 副作用 | 注意事项 |
| --- | --- | --- |
| `setup-dependencies.ps1` | 解包 webapp、下载 NuGet DLL、改写 `PreConfig.js` 与 `index.html`、SHA256 校验 | 依赖本机 draw.io Desktop 的 `app.asar` |
| `build.ps1` | Roslyn 编译 Server/Tests，同步 `vendor`/`webapp`/`fixtures` 到 `out/` | 每次构建都会同步 `out/webapp` |
| `verify-offline.ps1` | 只读校验 | 安全 |
| `register.ps1` / `-Unregister` | 写/恢复 HKCU 或 HKLM 注册表与 `.drawio` 关联 | 首次注册会写备份文件；反注册按备份恢复 |
| `verify-registry.ps1` | 只读校验 13 项键值 | 安全 |
| `install.ps1` / `-Uninstall` | 安装到 `%LOCALAPPDATA%\DrawioOleServer`，复用 `register.ps1` | 卸载会精确恢复 `.drawio` 原关联 |
| `_test-run.ps1` | 运行测试，超时强杀 Tests.exe 与新服务器进程 | 需先 `. scripts\_test-run.ps1` 再 `Invoke-TestSuite @('all')` |
| `verify-offline-traffic.ps1` | 启动 PowerPoint 完成插入/激活/保存，采样 WebView2 TCP 并解析 Chromium net-log；临时设置 `DRAWIO_OLE_DIAG=1`/`DRAWIO_OLE_NETLOG` | 需无残留 PowerPoint 自动化实例，否则 net-log 不生成；全量验收中安排在所有 Office 步骤之前 |
| `test-*.ps1` / `acceptance.ps1` | 启动 Office/WPS、修改注册表、创建/删除 `*.pptx` | `acceptance.ps1` 用 `try/finally` 恢复验收前注册状态，并先清空服务端日志 |

## 5. 常用命令

```powershell
# 依赖准备 + 编译 + 注册 + 严格校验
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\setup-dependencies.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File build.ps1 -Target All
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\verify-offline.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\register.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\verify-registry.ps1

# 带超时保护的单元测试（推荐，可单独跑 com/storage/preview/editor/file/reopen/realfile）
. .\scripts\_test-run.ps1
Invoke-TestSuite @('all')

# 单个真实文件测试
. .\scripts\_test-run.ps1
Invoke-TestSuite @('realfile', 'E:\path\to\diagram.drawio')

# 离线流量实证（Chromium net-log + WebView2 进程 TCP 采样；需先关闭已有 PowerPoint 窗口实例）
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\verify-offline-traffic.ps1

# 全量验收（会启动 PowerPoint/WPS，改注册表；结束后自动恢复注册状态）
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\acceptance.ps1
```

构建环境：Windows、VS 2022 Community（Roslyn `csc.exe`）、.NET Framework 4.8 运行时（4.7.2 引用程序集）、Windows SDK 10.0.26100、WebView2 Evergreen Runtime。

## 6. 验证基线与待办

已验证（最新）：完整 `scripts/acceptance.ps1` → `ACCEPTANCE PASS`（含 `EditPropagationTests` 修改/新增/删除图形回流与 PowerPoint 真实键盘删除+保存回流）（含 PowerPoint/WPS 集成、关闭/重开/真实点 X、无服务器查看）；`DrawioOleServer.Tests.exe all` 六个套件（含 Advise/Clone/Draw/离线白名单/损坏数据/属性转义/viewBox 原点回归）；`verify-offline.ps1`；`verify-offline-traffic.ps1` Chromium net-log 实证零外部内容请求（26 条 URL 中非本地内容 0 条，仅 Edge WebView2 运行时自身配置/SmartScreen 连接）；`.drawio` 备份刷新与反注册恢复；`_test-run.ps1` 正常与失败反向验证；临时 profile 目录从 19 个降至 2 个。

待办（按优先级）：
1. Word UI「插入 → 对象 → 双击 → 保存回流」人工验证（自动化在 `InlineShapes.AddOLEObject` 处挂起，连内置 `Excel.Sheet.12` 也一样，属本机 Word 自动化阻塞，2026-12-31 已再次复核）。
2. 已知限制：WPS 对文件名含多个 `.` 的 `.drawio` 有解析缺陷（用 `scripts/_sample.ps1` 选单文件名点号样本规避）；WMF 回退不保留 EMF+ 专有记录；仅 x64，无 MSI/签名；`PreviewTests` 未校验字形记录、初始 Bounds 用外窗尺寸。

## 7. 故障排查入口

- 服务端日志：`%LOCALAPPDATA%\DrawioOleServer\drawio-ole-server.log`（行首 `[pid:tid]`，2 MB 轮转 `.1`）。排查关闭重开、WebView2 初始化失败、出网拦截先看 `BLOCKED external`、`EXE START/EXIT`、`WebView2 temp cleanup`。
- 测试输出：`%TEMP%\drawio-ole-test-stdout.log` 与 `drawio-ole-test-stderr.log`。
- 卡住/孤儿进程：先查 `Get-CimInstance Win32_Process -Filter "Name='DrawioOleServer.exe' OR Name='DrawioOleServer.Tests.exe'"`，只终止 `<repo>\out\*` 下的进程；`acceptance.ps1` 启动前也会清理。
- 出现 `REGDB_E_CLASSNOTREG` 先跑 `verify-registry.ps1` 查 `InprocHandler32` 与 `PersistentHandler`；出现 `0x80070578` 查 `s_pendingClose` 排空；出现 `0x80070005`/空白预览查 `System.Numerics.Vectors.dll` 与 `PreviewSelfCheck`。
