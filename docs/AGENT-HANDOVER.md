# 接手智能体速启清单 — draw.io OLE 服务器

> 面向接手本项目的智能体。目标是先建立正确的操作边界，再动手改代码。
> 详细技术原理、踩坑史与决策依据见 `docs/HANDOVER.md`；需求权威来源见 `docs/superpowers/specs/2026-12-30-ole-drawio-server-design.md`。
> 最后更新：2027-01-02（v1.3.4：WPS 编辑退出预览修复、字体映射/回退与富文本加粗修复、20 个用例的 SVG/EMF 视觉回归测试与 acceptance 门禁）。

## 1. 一分钟概览

项目在 `<repo>`，是 Windows 进程外 OLE 本地服务器（C# / .NET Framework 4.8 / x64，WebView2 + 解包的 draw.io webapp 33.0.9），让 draw.io 图形像 Visio 对象一样嵌入 Word / PowerPoint / WPS：未激活态显示缓存的真矢量 EMF 预览，双击弹出独立离线编辑窗口，保存后 XML 与预览回流到 OLE 复合文档。

当前仓库状态：

- 分支 `main`，`origin = git@github.com:kbkpbot/DrawioOleServer.git`；已发布 GitHub Release `v1.3.4`（含 `DrawioOleServer-v1.3.4-win-x64.zip`），后续修复持续推送至 `main`。
- 最近提交：v1.3.4 包含 `e70b421`（WPS 编辑保存退出后预览灰显/停留编辑态修复）、`525744b`（字体映射与 fallback 修复，避免 Helvetica/CJK 回落）、`f6d8eba`（保留 draw.io 富文本加粗并保留空格）、`e90eede`（常见中文字体视觉回归用例）、`f593c02`（非 Word 关闭通知与测试残留清理加固）、`63f8ec1`（WPS 二次激活重入死锁与 m_lastPreviewXml 同步修复）；更早包括 `41790b8`（Word 连续两次双击激活保存写回为空）、`a79bbcb`（Word 右键 Open 自定义动词 1）等。
- `.gitignore` 忽略 `vendor/`、`webapp/`、`out/`、`*.drawio`、`*.pptx`、`*.docx`、`*.vsdx`、`.workbuddy/`；测试夹具跟踪 `fixtures/word-reactivate.docx`、`fixtures/sample.drawio`、`fixtures/visual/*.drawio`（19 个视觉夹具）与 `fixtures/drawio-export.svg`。
- **验证边界（2027-01-02）**：9 个单元测试套件 `ALL PASS`（`ComContract`、`ComBoundaryTests`、`BoundaryTests`、`StorageTests`、`PreviewTests`、`EditorTests`、`PersistFileTests`、`ReopenTests`、`EditPropagationTests`，`DRAWIO_OLE_DIAG=1` 约 10 秒）；`scripts/acceptance.ps1` 全量回归 `ACCEPTANCE PASS`（最新 2027-01-02，702 秒，含 visual 20/20 门禁、PowerPoint/WPS/Excel 集成、关闭重开、点 X 是/否/取消、编辑传播、离线流量实证、Word 连续两次双击保存、WPS 编辑退出状态与预览刷新、WPS 表格/文字、无服务器查看；其中 `test-word-reactivate.ps1` 第 1 次瞬时失败后重试通过，验收结束后无残留 OLE/WebView2/WPS/Office 进程，详见 `docs/acceptance-notes.md`）。
- **WebView2 GPU 沙箱**：`EditorWindow.SharedEnvironment` 现在固定追加 `--disable-gpu-sandbox`。部分 Win10 + 显卡驱动组合下 GPU 进程的沙箱启动被系统拒绝（`0xC0000022`），Chromium 重试 9 次后 `FATAL: GPU process isn't usable` 并主动 `int 3`，表现为**编辑器窗口一片空白**且隐藏预览 WebView 15 秒超时。排查时可用环境变量 `DRAWIO_OLE_BROWSER_ARGS` 覆盖全部附加参数（如 `--no-sandbox` 对照），`DRAWIO_OLE_DIAG=1` + `DRAWIO_OLE_BROWSER_ARGS="--enable-logging --v=1"` 会在 `%TEMP%\drawio-ole-server-wv2-<pid>\EBWebView\chrome_debug.log` 留下浏览器日志。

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
- `MiscStatus\1 = 655376`（按 `oleidl.h`：`OLEMISC_SETCLIENTSITEFIRST 0x20000 | OLEMISC_IGNOREACTIVATEWHENVISIBLE 0x80000 | OLEMISC_CANTLINKINSIDE 0x10`）**不得包含 `OLEMISC_RECOMPOSEONRESIZE (0x1)`**：Word 见此位会锁定 OLE 预览尺寸、忽略 `InlineShape.Width/Height` 缩放；`GetMiscStatus` 与注册表必须一致，`scripts/test-word-resize.ps1` 为回归。`Insertable` 是注册表键，不存在 `OLEMISC_INSERTABLE`。
- 自定义 in-process handler（`src/OleHandler/DrawioOleHandler.cpp`）为实验特性，默认不启用（`InprocHandler32=ole32.dll`）：启用会令 WPS 插入超时，勿默认打开 `register.ps1 -UseCustomHandler`；重新注册默认分支会清理 `CLSID\$oleHandler` 残留键，诊断日志仅在设置 `DRAWIO_OLE_HANDLER_LOG=1` 时写入 `%TEMP%\drawio-ole-handler.log`。
- Word「由文件创建」双击编辑保存回流已修复（`41790b8`）：**Word 容器**（`IsWordContainer()`，按 `SetHostNames` 应用名含 `Word` 判断）在编辑窗口关闭后不发送 `OnShowWindow(false)`/`SendOnClose`，连续两次双击编辑均能把 XML 写回 `word/embeddings/oleObject1.bin`，见 `scripts/test-word-reactivate.ps1`；非 Word 容器仍按 MSDN/下面条目发送这两项通知。`RememberWordData`/`RestoreWordActivationData` 仍用于为 Word COM 路径下未调用 `IPersistStorage::Load` 的激活实例恢复显示 XML；`scripts/test-word-file-insert.ps1`（`AddOLEObject('DrawioOle.Document', file, $false)` 诊断）仍失败，不纳入验收。
- Word COM 自动化不要用 `$sh.OLEFormat.Activate()`（wdOLEVerbPrimary 使 Word 进入就地激活态，`SaveAs2` 会间歇死锁）；改用 `DoVerb(-2)`（wdOLEVerbOpen）、`Options.SaveInterval = 0`、显式 `[string]` 路径，且保存退出后不要调用 `DoVerb(-3)`（会导致 0 字节 oleObject1.bin）。见 `scripts/test-word-edit.ps1`。
- 隐藏预览 WebView2 在 DPI 感知下 `view.scale` 可能为 0.01，draw.io 33.x `getSvg()` 会以 `F=1/scale=100` 导出并丢弃细线/曲线/虚线；`EmbedBridge.ExportSvg` 必须先调用 `window.__oleSetPreviewScale(1)` 重置视图缩放。
- draw.io 33.x 导出 SVG 带 `light-dark(rgb(...), rgb(...))` 与 `var(--ge-adaptive-fg, ...)`；SVG.NET 3.4.8（最新稳定版）不识别这些值会把浅色填充渲染为黑色，必须经 `SvgNetPreviewConverter.NormalizeAdaptiveColors` 归一化为浅色模式后再交给 Svg.NET。
- 官方接口契约红线（详见 `docs/com-interface-audit.md`）：`GetClipboardData` 输出 `IDataObject*` 而非 `IUnknown*`；`IPersistStorage::Save` 后进入 NoScribble，必须 `SaveCompleted` 才回到 Normal（`SaveStorageNow` 只在 Normal 写）；`IPersistFile::GetCurFile` 无文件时返回 `S_FALSE` + `"*.drawio"`；窗口化 `IViewObject::Draw` 拒绝 NULL bounds/DC；`Unfreeze` 返回 `OLE_E_NOCONNECTION`；`IEnum*::Next` 校验 `rgelt`/`pceltFetched` 空指针。`IDataObject::DAdvise` 必须接受通配符建议与高位 `advf` 标志，勿收紧校验。
- Word 编辑保存回流依赖 `DrawioOleObject.SetStorage`/`SaveStorageNow`：`InitNew`/`Load`/`SaveCompleted` 保存容器 `IStorage`，`ApplyEditorResult` 先 `OleStorage.SaveTo(m_stg, m_data)` 提交再调 `IOleClientSite::SaveObject()`；否则 Word 只回call `SaveCompleted(NULL)` 而不执行 `IPersistStorage::Save`，产生 0 字节 `oleObject1.bin` 与「无法撤消」弹窗。**编辑窗口关闭（保存并退出）后的通知按容器区分（`IsWordContainer()`）**：对 Word 不要发送 `OnShowWindow(false)` 或 `SendOnClose`，否则 Word 会在下一次双击激活前调用 `HandsOffStorage` + `SaveCompleted(NULL)` 走重载路径，随后 `SaveObject` 只回 `SaveCompleted(NULL)`，文档保存把 `oleObject*.bin` 写成 0 字节；对非 Word 容器（WPS/PowerPoint/Excel 等）`NotifyChanged` 末尾由 `HideIfShown()` 发送 `OnShowWindow(false)`，且 `OnEditorClosed()` 在未经过 `NotifyChanged` 的关闭路径（放弃/未修改/导出失败）也会先 `HideIfShown()` 再发送 `SendOnClose`，否则 WPS 返回后仍处于编辑占位状态（预览显示灰色）且不调用 Unadvise。回归脚本：`scripts/test-word-reactivate.ps1`（Word 连续两次双击，不发送这两项）、`scripts/test-wps-edit-preview.ps1`（WPS 演示编辑保存退出与无保存关闭两条路径，必须发送并使 WPS Unadvise）。
- 要让对象出现在 Office「插入 → 对象 → 新建」列表：① 必须 **HKLM 机器级注册**（`install.ps1 -Machine`，可用 `-Dest` 指定任意盘符）；② 必须在 **ProgID 直接子项** `DrawioOle.Document` 下注册 `Insertable`、`DocObject=0`、`protocol\StdFileEditing\server`/`verb\0`；仅写 CLSID 子项不会出现在列表（MSDN `OleUIInsertObject` / `Protocol\StdFileEditing`）。`register.ps1` 接受 `-ExePath`，`install.ps1` 传入实际安装路径。
- **COM 路径解析与缓存**：HKCU 每用户注册存在时优先于 HKLM（`HKCR` 合并视图，实测 10:22：HKCU 指向 `%LOCALAPPDATA%`、HKLM 指向 `Program Files` 时，实际激活启动 `%LOCALAPPDATA%` 副本）；HKCU 键缺失时回退到 HKLM 的 `C:\Program Files\DrawioOleServer\DrawioOleServer.exe`。但 rpcss 会缓存 CLSID→`LocalServer32` 路径：改写注册表后可能仍启动旧路径，删除 HKCU 的 CLSID 键或重启（等待缓存失效）才会重新解析；这正是之前「注册改了却仍启动 `out\DrawioOleServer.exe`」的原因。因此更新代码后应把 `out`、`%LOCALAPPDATA%` 与 `Program Files` 三处副本保持同一构建（`install.ps1` 更新 HKCU，管理员 `install.ps1 -Machine` 更新 HKLM；每用户安装检测到 HKLM 会打印警告）。
- 写注册表默认值必须用 `[Microsoft.Win32.Registry]::CurrentUser.CreateSubKey(...).SetValue('', ...)`；`Set-ItemProperty -Name '(default)'` 在新键上静默失败。
- `register.ps1` 首次注册前备份 `.drawio` 原关联到 `%LOCALAPPDATA%\DrawioOleServerAssoc\`（`-Machine` 使用 `%ProgramData%\DrawioOleServerAssoc\`，并兼容读取旧版放在 `%LOCALAPPDATA%` 的 machine 备份），用户改动关联后刷新备份，反注册按备份精确恢复。**禁止直接 `Remove-Item "$base\.drawio" -Recurse`**，那会删除用户原有 draw.io Desktop 关联。

### 3.2 线程、窗口与生命周期
- OLE 调用落在 MTA RPC 线程；WebView2 与窗口操作必须在 STA 主线程，经 `Program.RunOnSta(Action)` 封送；已在 STA 线程时直接执行避免自锁。
- 窗口类 `DrawioOleEditor` 的 WndProc **必须是静态回调** + `s_byHwnd` 路由；曾因委托绑定首个实例导致关闭后第二次双击打不开。
- `WM_CLOSE` 由 `InstanceWndProc` 拦截：通过 `EmbedBridge` 闭包钩子 `__oleQueryModified` **异步**查询 `editor.modified`（绝不在 `WM_CLOSE` 内同步泵消息或调 `IOleClientSite::SaveObject()`，否则与 WPS 跨套间重入死锁）；已修改时按系统语言弹 Yes/No/Cancel（32 种语言，按钮由 Windows 本地化），Yes 调用 `__oleSaveAndExit` 走保存回流再延迟关闭，No 丢弃，Cancel 保留；未修改直接 `PostMessage(WM_CLOSE)` 并设 `m_forceClose`。清理在 `WM_DESTROY`；WebView2 Controller 进 `s_pendingClose` 队列，下次 `Create()` 前 `DrainPendingControllers()` 排空，否则报 `0x80070578`。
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
- 预览唯一来源是 draw.io 导出官方 SVG（隐藏 `PreviewRenderer` 或编辑器 `save/export`），再经 SVG.NET 转真矢量 EMF + WMF；自绘 `XmlToSvg` 已删除，导出失败时保留原预览；编辑器 `WM_DESTROY` 时 `ForceRefreshPreview()` 强制重生成。SVG.NET 3.4.8 中文字体别名由 `RegisterLocalizedFonts()` 动态注册本机中英字体别名解决（勿用描边合成粗体）；禁止给已安装字体名建 fallback 组（SVG.NET `FindFont` 按组顺序取第一个已安装项，会造成 `Times New Roman → Georgia` 这类劫持）；`Helvetica` 等缺失西文字体映射到 Arial，含 CJK 的文本由 `NormalizeCjkFontFamilies()` 改写为 CJK 字体族（默认 `Microsoft YaHei`），避免 GDI 回退宋体/丢粗体。draw.io 富文本加粗（`<b>`/`<strong>`/内联 `font-weight`）只存在于 `<foreignObject>`，同一 `<switch>` 的 `<text>` 回退为纯文本，`PromoteHtmlTextFormatting()` 在删除 `<foreignObject>` 前把整段加粗提升为 `<text font-weight="bold">`，局部加粗用普通文本节点 + `<tspan font-weight="bold">` 并加 `xml:space="preserve"` 保留空格。
- 视觉回归测试：`DrawioOleServer.Tests.exe visual`（`tests/VisualTests.cs`）与 `scripts\test-visual.ps1` 对比 draw.io 官方 PNG 与 EMF 回放图（白底归一化、像素差异率 + 11×11 高斯 SSIM，每用例阈值集中在 `Cases`）；20 个夹具在 `fixtures/visual/` + `fixtures/sample.drawio`（含常见中文字体扩展 `text-cjk-extended`）；报告输出 `out\visual-report\`；`scripts\acceptance.ps1` 在构建后自动运行该门禁；`DrawioOleServer.Tests.exe all` 不包含 visual 套件。
- OLE 通知严格按 MSDN / DsoFramer 协议（\AdviseHolders.cs\）：\SendOnDataChange\（内部调用 \GetData(CF_METAFILEPICT)\ 供默认处理程序刷新缓存）→ \OnViewChange\ → \SaveObject\ → \SendOnSave\ → \RequestNewObjectLayout\；非 Word 容器编辑窗口关闭后再执行 `HideIfShown()`（`OnShowWindow(false)`）与 `OleAdviseHolder.SendOnClose()`，Word 容器跳过这两项（否则二次激活保存写 0 字节）；容器主动 `IOleObject::Close` 时始终由 `HideIfShown()` 发送 `OnShowWindow(false)`；勿用 \CreateOleAdviseHolder\（STA 对象在 MTA RPC 线程 QI 失败）。
- 随包依赖缺一不可：`Svg.dll` 3.4.8 (MS-PL)、`ExCSS.dll` 4.2.3、`System.Memory.dll` 4.0.1.2、`System.Runtime.CompilerServices.Unsafe.dll` 4.0.4.1、`System.Numerics.Vectors.dll` 4.1.4.0。缺 `System.Numerics.Vectors` 时 `SvgUnitConverter.Parse` 静默失败，带小数坐标的 `<rect>` 全变 0 导致填充丢失；`PreviewSelfCheck` 启动自检。
- `IDataObject` 同时提供 `CF_ENHMETAFILE`（真矢量 EMF）与 `CF_METAFILEPICT`（EMF GDI 记录重放为 WMF）；PowerPoint/WPS 保存刷新预览实际请求 `CF_METAFILEPICT`，只给 cf=14 不会更新 `ppt/media/image*.emf`。
- 每个服务器进程独立 WebView2 user-data 目录 `%TEMP%\drawio-ole-server-wv2-<pid>`；启动与退出时 `Program.CleanupWebView2Temp()` 清理本进程及 owner pid 已退出的陈旧目录。
- `EditorWindow.SharedEnvironment` 固定追加 `--disable-gpu-sandbox`（`DRAWIO_OLE_BROWSER_ARGS` 可整体覆盖，供诊断）。原因：Win10 19044 + AMD 驱动 + WebView2 159 实测 GPU 进程沙箱启动被拒（`0xC0000022`），`chrome_debug.log` 连续 9 次 `GPU process exited unexpectedly` 后 `FATAL: GPU process isn't usable`，浏览器进程 `int 3` 自毁（Crashpad 转储异常码 `0x80000003`），编辑器和隐藏预览全空白/超时；`--disable-gpu` 无效（GPU 进程照样启动），仅 `--disable-gpu-sandbox` 或 `--no-sandbox` 有效，取前者以保留渲染器/实用进程沙箱。

### 3.5 资源与内存防线
改动涉及以下路径时务必保持释放配对：`OfflineWebView.Detach()` + `EmbedBridge.Dispose()` 解绑事件与释放 3 个 `ManualResetEventSlim`；`QueueControllerClose` 排空 Controller；`OleObject.SetSite`/`Unadvise`/`MarkClosed` 释放 COM 引用；`PreviewConverter.CreateEmfBytes`/`EmfToWmf`/`BuildMetafilePict` 与 `OleObject.AllocGlobal` 在异常路径释放 HDC/HEMF/HGLOBAL；`Log` 使用进程内锁 + 跨进程命名 Mutex `Local\DrawioOleServerLog` 与 2 MB 轮转；`BuildClipboardStorageBytes` finally 删临时文件；`scripts/_test-run.ps1` 超时后清理 Tests.exe 及新启动的服务器进程。

### 3.6 工程与脚本约束
- **所有 `.ps1` 与 `build.ps1` 必须纯 ASCII**：Windows PowerShell 5.1 以 ANSI 读取无 BOM UTF-8，中文注释会吞掉下一行赋值。提交前用 `LC_ALL=C grep -qP '[^\x00-\x7F]'` 检查。
- 测试统一走 `scripts/_test-run.ps1` 的 `Invoke-TestSuite`（180 秒超时 + 退出码与 `ALL PASS` 双重校验）；直接 `DrawioOleServer.Tests.exe all` 在异常弹窗场景下可能挂起。
- 提交信息含中文时，用 Write 工具写 UTF-8 无 BOM 临时文件，再执行 `git -c i18n.commitEncoding=UTF-8 commit -F <file>`；不要在 PowerShell 用 `git commit -m` 传中文（会落 GBK 乱码）。
- GUI 截图/点击脚本必须显式 `SetProcessDPIAware()`，否则 200% 缩放下物理坐标与虚拟坐标相差一倍；编辑器窗口按 `SystemInformation.WorkingArea` 的 72%×78% 自适应并居中。

## 4. 操作安全矩阵

| 脚本 | 副作用 | 注意事项 |
| --- | --- | --- |
| `setup-dependencies.ps1` | 解包 webapp、下载 NuGet DLL、改写 `PreConfig.js` 与 `index.html`、SHA256 校验 | 依赖本机 draw.io Desktop 的 `app.asar` |
| `build.ps1` | Roslyn 编译 Server/Tests，同步 `vendor`/`webapp`/`fixtures` 到 `out/` | 每次构建都会同步 `out/webapp` |
| `verify-offline.ps1` | 只读校验 | 安全 |
| `register.ps1` / `-Unregister` | 写/恢复 HKCU 或 HKLM 注册表与 `.drawio` 关联 | 首次注册会写备份文件；反注册按备份恢复 |
| `verify-registry.ps1` | 只读校验默认 24 项键值（含 `.drawio` 关联、`DrawioOle.Document` 默认值、持久处理器 CLSID；`-UseCustomHandler` 时 27 项） | 安全 |
| `install.ps1` / `-Uninstall` | 默认安装到 `%LOCALAPPDATA%\DrawioOleServer`（`-Machine` 为 `%ProgramFiles%\DrawioOleServer`），可 `-Dest` 指定任意目录，复用 `register.ps1 -ExePath` | 卸载需传相同 `-Machine`/`-Dest`；精确恢复 `.drawio` 原关联；复制最新 EXE 后须重跑以更新已安装版本 |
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

# 全量验收（会启动 PowerPoint/WPS，改注册表；每步 180 秒超时保护，结束后自动恢复注册状态）
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\acceptance.ps1

# 机器级安装（使 Draw.io Diagram 出现在插入对象列表；管理员执行，-Dest 可选）
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\install.ps1 -Machine [-Dest D:\Apps\DrawioOleServer]

# 生成本地 ZIP 发行包
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\make-release.ps1 -Version v1.3.4
```

构建环境：Windows、VS 2022（任意版本，由 `vswhere` 自动发现 Roslyn `csc.exe`）、.NET Framework 4.7.2+ 引用程序集、Python 3（解包 `app.asar`）、draw.io Desktop、WebView2 Evergreen Runtime。

## 6. 验证基线与待办

已验证（最新，2027-01-02）：`DRAWIO_OLE_DIAG=1` 下 `DrawioOleServer.Tests.exe all` → 9 个套件 `ALL PASS`（约 10 秒，含新增 `GetMoniker(UNASSIGN)` 断言与 `IViewObject2.Draw(dwContinue: UIntPtr)` 合约）。完整 `scripts/acceptance.ps1` → `ACCEPTANCE PASS`（2027-01-02，702 秒，含 `visual` 20/20、PowerPoint/WPS/Excel 集成、关闭重开、点 X 是/否/取消、编辑传播、离线流量实证、Word 连续两次双击保存 `test-word-reactivate.ps1`、WPS 编辑退出状态与预览刷新 `test-wps-edit-preview.ps1`、WPS 表格/文字、无服务器查看；`test-word-reactivate.ps1` 第 1 次瞬时重试后通过，无残留测试 host 进程）；`test-register-rollback.ps1` 通过；`test-word-edit.ps1`/`test-editor-edit-propagation.ps1`/`verify-content-fit.ps1` 定向通过；临时 Release ZIP 布局经 `install.ps1` 安装/卸载验证；全部 `.ps1`/`build.ps1` PowerShell 5.1 解析 0 错误且纯 ASCII。`verify-offline.ps1` 与 `verify-offline-traffic.ps1`（Chromium net-log 实证零外部内容请求）；`.drawio` 关联备份/恢复；`-Dest` 自定义盘符安装/卸载。验收脚本已加固：`Invoke-SafeRemove` 存在性守卫避免重复运行时 safe-delete 对不存在文件 fail-closed，瞬时 GUI 错误加入重试名单，每步结束/失败后清理测试 OLE/WebView2 进程。

待办（按优先级）：
1. Word 连续两次双击编辑保存已由 `scripts/test-word-reactivate.ps1` 自动化覆盖；若改动产品源码后需同步三处安装副本（`out`、`%LOCALAPPDATA%`、`Program Files`），注意非确定性编译会导致各次构建哈希不同，功能一致即可。
2. 200% 系统缩放下 PowerPoint 缓存 EMF 留白（已知 PowerPoint 缓存转换限制；100% 缩放完全贴合）；WPS 对文件名含多个 `.` 的 `.drawio` 解析缺陷（用 `scripts/_sample.ps1` 规避）；WMF 回退不保留 EMF+ 专有记录；仅 x64，无 MSI/签名。
3. `IDataObject::GetDataHere` 在错误 `tymed` 时由 RPC 封送层先返回 `DV_E_TYMED`（`0x80040069`），进程内才走到实现返回 `DV_E_FORMATETC`；跨进程测试只断言错误路径 HRESULT 为负/非 S_OK，具体值以进程内测试为准。

## 7. 故障排查入口

- 服务端日志：`%LOCALAPPDATA%\DrawioOleServer\drawio-ole-server.log`（行首 `[pid:tid]`，2 MB 轮转 `.1`）。排查关闭重开、WebView2 初始化失败、出网拦截先看 `BLOCKED external`、`EXE START/EXIT`、`WebView2 temp cleanup`。
- 测试输出：`%TEMP%\drawio-ole-test-stdout.log` 与 `drawio-ole-test-stderr.log`。
- 卡住/孤儿进程：先查 `Get-CimInstance Win32_Process -Filter "Name='DrawioOleServer.exe' OR Name='DrawioOleServer.Tests.exe'"`，只终止 `<repo>\out\*` 下的进程；`acceptance.ps1` 启动前也会清理。
- 出现 `REGDB_E_CLASSNOTREG` 先跑 `verify-registry.ps1` 查 `InprocHandler32` 与 `PersistentHandler`；出现 `0x80070578` 查 `s_pendingClose` 排空；出现 `0x80070005`/空白预览查 `System.Numerics.Vectors.dll` 与 `PreviewSelfCheck`。
- **编辑器整页空白 / 预览 15 秒超时**：先看 `%TEMP%\drawio-ole-server-wv2-<pid>\EBWebView\Crashpad\reports\*.dmp` 是否有 `0x80000003`，再看同样方式采集的 `chrome_debug.log` 是否 `GPU process exited unexpectedly: exit_code=-1073741790`。若是，确认 `EditorWindow.SharedEnvironment` 的 `--disable-gpu-sandbox` 未被 `DRAWIO_OLE_BROWSER_ARGS` 覆盖；也可临时设 `DRAWIO_OLE_BROWSER_ARGS="--no-sandbox"` 对照。
- **打开的是旧版服务器**：同时查 HKCU `Software\Classes\CLSID\{9C4A6E10-...}\LocalServer32` 与 HKLM `SOFTWARE\Classes\CLSID\{9C4A6E10-...}\LocalServer32`，确认两者指向的 exe 与 `out\DrawioOleServer.exe` 的 SHA256 一致；若刚改写注册表但激活仍走旧路径，是 rpcss 缓存所致，删除 HKCU CLSID 键或重启后再试。
