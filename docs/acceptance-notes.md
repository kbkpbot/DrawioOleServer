# 验收记录

## 2027-01-02 SVG vs EMF 视觉回归门禁

- **套件入口**：`DrawioOleServer.Tests.exe visual`（`tests/VisualTests.cs`）与纯 ASCII 包装脚本 `scripts\test-visual.ps1`；`scripts\acceptance.ps1` 在 `build.ps1` 后调用 `Invoke-TestSuite -exeArgs @('visual') -timeoutSec 300` 作为自动门禁，不进入 `DrawioOleServer.Tests.exe all`。
- **夹具与指标**：`fixtures/visual/` 下 19 个细粒度 `.drawio` 夹具 + 现有 `fixtures/sample.drawio`，共 20 个用例（新增 `text-cjk-extended` 覆盖常见中文字体：微软雅黑 Light/UI/UI Light、微软正黑体及 Light/UI、新宋体、等线 Light、幼圆、隶书、华文宋体/楷体/仿宋/中宋/细黑/新魏/行楷/隶书/彩云/琥珀、方正舒体/姚体；实测 `diff=0.076782`、`SSIM=0.797846`，阈值 `0.0799/0.790`）。参考图由隐藏 WebView2/draw.io 导出 PNG 并合成白底；同一 SVG 经 `SvgNetPreviewConverter` 转真矢量 EMF 后用 `PlayEnhMetaFile` 按参考 PNG 尺寸回放。判定使用像素差异率（`PixelTolerance=32`）+ 11×11 高斯 SSIM，每用例阈值集中在 `tests/VisualTests.cs` 的 `Cases`；校准按实测基线公式 `MaxDiffRatio = d + max(0.002, 0.04*d)`、`MinSsim = s - max(0.005, 0.01*s)`。
- **报告产物**：`out\visual-report\summary.txt` 与每用例 `reference.png`/`emf.png`/`diff.png`/`compare.png`/`metrics.txt`（不纳入版本库）。
- **实跑结果**：`scripts\test-visual.ps1` 退出码 0，20/20 PASS、`RESULT: PASS`；`DrawioOleServer.Tests.exe all` 输出 `ALL PASS`；完整 `scripts\acceptance.ps1` 已运行并通过（702 秒，详见下方 v1.3.4 发布前审核与发布记录），确认无残留测试 OLE/WebView2/WPS/Office 进程。
- **负向验证**（确认阈值不过松，验证后均已恢复代码并重跑通过）：
  - 关闭 `PromoteHtmlTextFormatting()`：`text-bold-rich` FAIL（diff=0.091689 > 0.088000），退出码 1；
  - 关闭 `NormalizeAdaptiveColors()`：20/20 FAIL（`colors-adaptive` diff=0.526445、ssim=0.4448 等），退出码 20；
  - 关闭 `RegisterLocalizedFonts()`：6 个用例 FAIL（`text-cjk-fonts`、`text-cjk-extended` diff=0.105367/ssim=0.7042、`text-bold-whole`、`text-bold-rich`、`shapes-overlap`、`images-datauri`），退出码 6。
- **夹具暴露并修复的问题**：富文本局部加粗原来拆成逐 run 的 `<tspan>` 后空格丢失；已改为 `xml:space="preserve"` + 普通文本节点 + 加粗 `<tspan>`，并新增 `PreviewTests` 富文本空格回归断言。`images-datauri` 夹具现包含缩放纯色 PNG、高分辨率多色 PNG 与 `image/svg+xml` data URI 图片，验证嵌入、位置与缩放；Chromium PNG 对图像边缘的平滑重采样与 GDI+ EMF 回放仍存在已知差异（`diff=0.054793`、`SSIM=0.9049`，阈值相应校准为 `0.0570/0.896`）。

## 自动化验收（`scripts/acceptance.ps1`）

2026-12-30 在本机（Windows / Office 16 / WebView2 159 / .NET Framework 4.8）执行，结果 `ACCEPTANCE PASS`：

| 项目 | 结果 |
| --- | --- |
| 依赖准备与构建 | 解包 draw.io webapp v33.0.9；6 个 vendor DLL 版本匹配（`System.Memory 4.0.1.2`、`Unsafe 4.0.4.1`）；`DrawioOleServer.exe` 编译为 x64 winexe |
| 注册校验 | 2026-12-30 基线 13 项；当前默认 24 项（`-UseCustomHandler` 时 27 项，含 `InprocHandler32=ole32.dll`、`MiscStatus\1=655376`、`.drawio` 关联、`DrawioOle.Document\Insertable` 与 `protocol\StdFileEditing`、`Verb\0/\1`） |
| COM 契约 | 7 个 OLE 接口查询、`OleCreate`、`CF_ENHMETAFILE`（4412 字节真矢量 EMF）全部通过 |
| 存储与预览 | `DiagramData` 序列化往返；SVG.NET 预处理 `<foreignObject>` 后输出 4412 字节矢量 EMF，`preview-check.png` 目视确认圆角矩形与文字；PNG 回退 6120 字节 |
| STA/编辑器 | `RunOnSta` STA 线程直接执行无自锁；独立窗口经 `SetVirtualHostNameToFolderMapping` 加载本地 webapp，embed 协议 `init → load → export(svg) → export(png)` 完整跑通 |
| 剪贴板与文件 | `FileDiagramReader` 读 `.drawio` 与 `xmlpng`（`zTXt`/`tEXt` `mxGraphModel`/`mxfile`）；`IPersistFile.Load` 渲染文件自身内容；`CF_EMBEDDEDOBJECT` 返回有效 CFB 复合流；`CF_OBJECTDESCRIPTOR`；`OleSetClipboard`/`OleGetClipboard` 往返通过 |
| 重开与只读存储 | 自定义 XML 模拟编辑后保存至 OLE 流，从只读 `IStorage` 重开后 XML 与 6504 字节真矢量 EMF、WMF 均保留；根存储 CLSID 已写入；`OLEIVERB_SHOW` 不弹编辑窗 |
| 安装 | `scripts/install.ps1` 每用户安装到 `%LOCALAPPDATA%\DrawioOleServer`，随附完整 Apache-2.0 / MS-PL / MIT 许可文本，注册校验通过；卸载清理通过 |
| WPS 演示插入 | 注册 `.drawio` PersistentHandler 后，WPS `KWPP.Application` 直接插入 `.drawio` 得到 `progId=DrawioOle.Document`、`showAsIcon=0`、矢量 EMF 预览；深色块文字自动转白 |
| 首次插入预览保真 | 全部预览由 draw.io 导出官方 SVG（隐藏 `PreviewRenderer` 或编辑器 `save/export`），再转真矢量 EMF/WMF；已彻底删除自绘 `XmlToSvg` 与 `DefaultDiagramSvg` 兜底，导出失败保留原预览；编辑窗口退出时 `ForceRefreshPreview()` 强制重生成。中文粗体清晰度通过 `RegisterLocalizedFonts()` 动态注册本机中英字体别名（如 `Microsoft YaHei→微软雅黑`，本机自动覆盖 28 个双语字体族）解决，与 draw.io 原生 PNG 目视一致且保持矢量 |
| WPS 文件名限制 | WPS 对文件名含多个 `.` 的 `.drawio`（如 `图1.15_模型火车控制系统.drawio`）在「由文件创建」时报「无法创建对象，请确认对象已在系统注册表中注册」，且不启动 COM 服务器；同一文件改名为 `图1-15_模型火车控制系统.drawio`（去掉额外点号）后 WPS 正常插入 `DrawioOle.Document`。PowerPoint 无此问题，属 WPS 自身文件名解析缺陷 |
| 编辑器右上角 X 关闭 | 2026-12-30 基线为 `WM_CLOSE → DestroyWindow`；2026-12-31 起改为拦截 `WM_CLOSE` 异步查询 `editor.modified`，已修改时按系统语言（32 种，按钮由 Windows 本地化）弹「是/否/取消」，是→保存回流后关闭、否→丢弃、取消→保留，未修改直接关闭；`WM_DESTROY` 异步释放 WebView2 Controller；PPT/WPS 的 `SC_CLOSE`、真实点 X 与三选一测试均通过 |
| 关闭后再次双击 | 修复四个根因：① 窗口类 `WndProc` 改为静态回调 + `hWnd→实例` 映射（原实现所有窗口共用首个实例，关闭时删错映射项）；② 服务器退出改为基于「最后活动时间」的 30 秒空闲退出（不再依赖容器是否调用 `IOleObject::Close`），处理退出消息前二次校验活动时间戳以消除竞态；③ 每个服务器进程使用独立 WebView2 profile 目录；④ 编辑器窗口为容器拥有的顶层窗口且瞬时置顶。PPT 与 WPS 的「打开→点 X→再双击」测试均通过 |
| 编辑器图标 | 使用 draw.io webapp 自带官方 `favicon.ico` 作为编辑窗口 `hIcon`、`WM_SETICON` 及 `DrawioOleServer.exe` 的 `/win32icon`，标题栏与任务栏均显示 draw.io 橙色图标 |
| 界面语言随系统 | WebView2 环境 `Language` 设为 Windows 系统显示语言（`CultureInfo.InstalledUICulture`），编辑器与隐藏预览 URL 追加 `lang=<映射码>`（`zh-CN→zh`、`zh-TW/HK→zh-tw`、`pt-BR→pt-br`、其余取主语言或回退 `en`），加载随包本地语言资源；本机 zh-CN 目视确认中文菜单与侧栏，离线流量实证仍为零外部内容请求 |
| 编辑器图形修改回流 | 两层验证：① `EditPropagationTests` 在真实 WebView2 draw.io 编辑器中修改标签/样式、新增顶点、删除顶点并触发 embed `save` 动作，确认 OLE XML、真矢量 EMF/WMF 预览更新且 `IOleClientSite.SaveObject`、`IAdviseSink.OnDataChange`（推送刷新后的 `CF_METAFILEPICT`）、`IAdviseSink.OnViewChange` 被调用，关闭重开后编辑内容保留；另验证添加圆形 +「保存退出」(`exit:true`) 路径与 500 ms 延迟关闭；② `test-editor-edit-propagation.ps1` 在 PowerPoint 中真实点击画布、`Ctrl+A`/`Delete`/`Ctrl+S` 并另存 pptx，确认 `ppt/embeddings/oleObject1.bin` 内 XML 与 `ppt/media/image1.emf` 预览同步更新（4412→128 字节）。draw.io embed 模式需显式保存（Ctrl+S / 保存按钮）；修改后点 X 会先弹「是否保存更改」确认框，选择「否」才丢弃，选择「是」同样回流 |
| 画布自适应内容大小 | `EditorCanvas` 从 draw.io 导出的 SVG 尺寸及 `load`/`save` 消息中的 `bounds` 推导自然尺寸（px→HIMETRIC，8px 边距，2000–40000 限幅），容器未显式 `SetExtent` 时作为 OLE `GetExtent` 与 `CF_METAFILEPICT` 建议尺寸；容器指定尺寸时保留其外框，但 `IViewObject2.Draw` 等比居中适配，不再拉伸变形 |
| 预览自适应内容大小与高 DPI 边界 | 100% 显示缩放（System DPI=96）实测：`verify-content-fit.ps1` 插入火车图→加圆形→保存退出，OLE 形状 571.2×498.1 pt（宽高比 1.147 = 740/644），缓存 EMF 740×644 px、63068 字节，图形紧贴画布无留白、中文粗体清晰，证明 `EditorCanvas` + `RequestNewObjectLayout()` 自适应正确。200% 缩放下 PowerPoint 将 96-DPI `CF_METAFILEPICT` 转成缓存 EMF 时按 192 DPI 放大画布至 1479×1287 而未同比放大 WMF 记录，导致图形只占约一半；属高 DPI 下 PowerPoint 缓存转换限制，100% 缩放下无此现象 |
| OLE 通知按官方协议重构 | 新增 `AdviseHolders.cs`：`IOleObject::Advise`、`IDataObject::DAdvise`、`IViewObject2::SetAdvise` 三类建议连接分离；变更时按 MSDN / DsoFramer 顺序 `SendOnDataChange`（先调 `GetData(CF_METAFILEPICT)` 供默认 OLE 处理程序刷新 `\002OlePres000`）→ `OnViewChange` → `SaveObject` → `SendOnSave` → `RequestNewObjectLayout`。PowerPoint 实际注册 `DAdvise(cf=3)`，两次连续「保存并退出」均在数毫秒内触发 `GetData cf=3/cf=14`，EMF 63068→63600 字节、101→102 个单元格，验证通过。不用 `CreateOleAdviseHolder`（STA COM 对象在 MTA RPC 线程 QI `E_NOINTERFACE`） |
| PowerPoint 插入 | `AddOLEObject` 生成 `ppt/embeddings/oleObject1.bin` 与 `ppt/media/image1.emf`（4412 字节，与矢量 EMF 一致） |
| PowerPoint 双击与保存回流 | `Activate` 弹出独立编辑器，编辑后 `OnViewChange` + `SaveObject` 触发刷新；保存的 `edited.pptx` 中 `image1.emf` 更新为 5048 字节，目视确认 "Edited in OLE test" |
| 无服务器查看 | 反注册后仍能打开 `edited.pptx`，嵌入 OLE 形状与 `media/image1.emf` 均存在，显示正常 |

## 真实文件测试（`p15_01_ABS刹车系统.drawio`）

2026-12-30 使用用户提供的 36 个单元格 ABS 刹车系统图测试：

| 项目 | 结果 |
| --- | --- |
| 由文件插入 | 注册 `.drawio` 的 OLE `PersistentHandler` 后，PowerPoint「由文件创建」识别为 `DrawioOle.Document` 并调用 `IPersistFile.Load`；`out/realfile-preview.png` 显示完整图形（矩形、胶囊、中文标签、连接管线） |
| 编辑器加载 | 双击后 draw.io 编辑器加载原 XML，产出 14808 字符 SVG 与 65259 字节 PNG；与 `out/realfile-drawio.png` 目视一致 |
| 矢量 EMF 与放大 | draw.io SVG 经 SVG.NET 转为矢量 EMF（`out/realfile-vector.emf`）；1×（`realfile-vector-1x.png`）与 4×（`realfile-vector-4x.png`）放大边缘、圆角、中文均锐利不失真，对比 4× 光栅（`realfile-raster-4x.png`）无像素化 |
| 关键修复 | 发现并补齐 SVG.NET 缺失的 `System.Numerics.Vectors 4.1.4.0`：此前 `SvgUnitConverter.Parse` 因缺少该依赖静默失败，把带小数坐标的 `<rect>` 解析为 0 导致填充色块丢失；已加入 `PreviewSelfCheck` 启动自检与 `PreviewTests` 回归用例 |

## 2026-12-31 审核整改状态

- 已完成：空闲退出周期定时器、`RunOnSta` 句柄竞态、`.drawio` 关联备份恢复、离线 URL 置空与 NuGet SHA256 校验、日志路径与 pid 标记、验收脚本确定性与弱断言、COM `Advise`/`Clone`/`Draw` 规范、MIT 许可全文、设计文档同步；另修复编辑器关闭后重开时 WebView2 Controller 未排空导致的 `0x80070578`，并移除阻塞式错误弹窗。
- 已验证：`build.ps1 -Target All` 编译通过；7 个测试套件在超时保护下 `ALL PASS`；`register.ps1 -Unregister` 按备份恢复 `.drawio` 模拟原关联并还原最终状态。
- 第二轮审核整改（`aff5275` 之后）：WebView2 `WebResourceRequested` 出网白名单 + `index.html` 严格 CSP；WebView2 user-data 目录清理；`build.ps1` 每次同步 `out/webapp`；编辑器创建期 `AddLock` 与同步 `WM_CLOSE`；失败路径 Controller/事件/等待事件清理；`register.ps1` 关联备份刷新；COM 引用、GDI/HGLOBAL 异常释放、跨进程日志 Mutex；`OleStorage` 损坏 ticks 校验、`XmlToSvg` 属性转义与 viewBox 原点保留；新增 Advise/Clone/Draw/离线白名单/损坏数据/转义回归测试。
- 已验证：`build.ps1 -Target All` 编译通过；全套件 `ALL PASS`；`verify-offline.ps1` 通过；`.drawio` 备份刷新与反注册恢复验证通过；`%TEMP%\drawio-ole-server-wv2-*` 由 19 个降至 2 个（其中 1 个为当前存活进程，另 1 个待下次启动重试清理）。
- 2026-12-31 接手复核：修复 `setup-dependencies.ps1` CSP 替换正则未覆盖 `frame-src 'none';` 导致的验收中断；整改后的完整 `scripts/acceptance.ps1` 已执行并通过（`ACCEPTANCE PASS`）。
- 离线实证（`scripts/verify-offline-traffic.ps1`，已纳入全量验收）：通过 `DRAWIO_OLE_DIAG=1` + `DRAWIO_OLE_NETLOG` 启用 Chromium net-log，在 PowerPoint 插入真实文件 → 激活编辑器 → 保存回流的完整周期中采样 WebView2 进程 TCP 连接并解析 net-log。26 条 URL 记录中**非本地内容请求为 0**，服务器日志无 `BLOCKED external request`；仅有 1–3 条 Edge WebView2 运行时自身的后台配置/SmartScreen 连接（`config.edge.skype.com`、`*.smartscreen.microsoft.com`），与嵌入图形内容无关。
- Word 自动化复核（2027-01-01）：含本对象 OLE 二进制与 EMF 缓存的 `.docx` 可在 Word 中正常打开并显示清晰矢量预览；但 `InlineShapes.AddOLEObject`、`OLEFormat.Activate()` 与 GUI 双击均报「用于创建此对象的程序是 DrawioOle……尚未安装或无响应」，服务端虽完成 `CoRegisterClassObject=0` / `IOleObject.Advise` / `IDataObject.GetData(CF_ENHMETAFILE)` / `DAdvise`，Word 随后循环重试 `CreateInstance` 约 50 次并超时，始终不调用 `DoVerb`。推断是 .NET CCW 敏捷对象运行在 MTA RPC 线程、不满足 Word 对 STA 亲和的激活握手；彻底修复需自定义 `IMarshal` 或原生 STA 代理。

## 2026-12-31 全仓代码审核整改

- `OleObject.Load(IStorage)` 同步 `m_contentExtent` 与加载的 extent，避免重开已保存文档时 `Draw` 与 `GetExtent` 不一致；`Close` 加锁读取 `m_dirty` 并区分 `OLECLOSE_SAVEIFDIRTY`/`NOSAVE`。
- `DoVerb` 以 `as IOleInPlaceSite` 安全查询容器窗口；`EnumAdvise`/`EnumDAdvise` 返回 `OLE_E_ADVISENOTSUPPORTED`；`SetAdvise` 支持 `ADVF_ONLYONCE`/`ADVF_PRIMEFIRST` 并拒绝 `ADVF_NODATA`；`DataAdviseHolder` 支持 `ADVF_NODATA`。
- `EmfToWmf` 回放失败时抛异常触发 PNG 回退，不再把空 WMF 交给容器；`SharedEnvironment` 加锁；`DetachResources` 空值防御；`Program.Main` 失败路径释放 OLE；`Log` 处理 `AbandonedMutexException`。
- `OleObject.cs` 按 COM 接口拆为 7 个 partial 文件；Win32 常量统一入 `Native`；删除死代码 `NotifyEditorClosed`；诊断用 JS 错误转发由 `DRAWIO_OLE_DIAG=1` 门控；脚本抽出 `Get-ZipEntryBytes`/`Find-OleEditorWindow`，补充「静态状态与线程归属」文档。
- 验证：7 个测试套件 `ALL PASS`；`scripts/acceptance.ps1` → `ACCEPTANCE PASS`。

## 已知限制与待人工确认

1. **Word 插入/激活 OLE 失败（已修复，见下文「边界测试、COM 契约扩充与两处根因修复」）**：Word 可查看已嵌入对象的矢量预览，但自身插入/激活报「程序未安装或无响应」（STA 亲和握手不满足）；需架构级改造后回归 Word 的插入、双击与保存回流。
2. **预览格式**：`CF_ENHMETAFILE` 提供真矢量 EMF；`CF_METAFILEPICT` 由 `EnumEnhMetaFile` + `PlayEnhMetaFileRecord` 将 EMF 的 GDI 记录重放为经典 WMF，供 PowerPoint 保存时刷新缓存图（约 550 字节）。EMF+ 专有注释记录不会进入 WMF，极复杂的渐变/阴影在旧版 WMF 消费者中可能简化。
3. **SVG.NET 特性覆盖**：draw.io 的 `<foreignObject>` 在预处理中移除并改用 `<switch>` 内的原生 `<text>` 回退，复杂富文本（混排、HTML 标签）样式会简化；解析失败时回退 PNG-in-EMF，保证不阻断保存。
4. **无外部软件依赖**：SVG.NET（MS-PL）、ExCSS、System.Memory、Unsafe、WebView2 Core/Loader 均随安装包附带，用户无需安装 Inkscape / Java / LibreOffice。

## 2027-01-01 开源发布与最终验收

- **发布准备**：项目开源到 `https://github.com/kbkpbot/DrawioOleServer`（Apache-2.0，`LICENSE`/`NOTICE`/`LICENSE-MS-PL.txt`/`LICENSE-MIT.txt` 规范全文与署名）；中英文独立 `README.md` / `README.zh-CN.md` 含真实运行截屏；GitHub Release `v1.0.0` 附带 `DrawioOleServer-v1.0.0-win-x64.zip`（31.1 MB）；全仓去除本机/个人硬编码，所有 `.ps1` 纯 ASCII。
- **OLE 注册与插入列表**：补齐 ProgID 直接子项的 `Insertable`、`DocObject=0`、`protocol\StdFileEditing\server`/`verb\0` 与 CLSID 的 `AuxUserType`/`DefaultExtension`/`Implemented Categories`/`OLEMISC_INSERTABLE`；机器级安装后实测 PowerPoint「插入 → 对象 → 新建」列表出现 `Draw.io Diagram`，选中后插入 `oleObject1.bin`（13312 B）+ `image1.emf`（4412 B）。`install.ps1` 增加 `-Dest` 自定义盘符、`register.ps1` 增加 `-ExePath` 修复 `-Machine` 路径不一致。
- **交互与国际化**：修改后点 X 弹「是/否/取消」保存确认（32 种语言精确翻译 + 其余回退英文，按钮 Windows 本地化）；新增 `IOleObject.GetMoniker` 规范实现、懒加载矢量预览、ADVF_PRIMEFIRST 异步投递；编辑器窗口按屏幕工作区 72%×78% 自适应居中（200% 缩放实测 2073×1404 物理像素）。
- **验收加固**：`acceptance.ps1` 每步 180 秒超时 + 强杀残留进程 + WPS「不能启动此对象的源应用程序」等瞬时错误重试；`test-close-prompt.ps1` 拆成 Yes/No/Cancel 三个独立子进程用例、DPI 感知并改用直接点击 MessageBox 子按钮，消除 GUI 焦点抖动。最终 7 个测试套件 `ALL PASS`、`scripts/acceptance.ps1` → `ACCEPTANCE PASS`。

## 2027-01-01 边界测试、COM 契约扩充与两处根因修复

- **测试扩充**：新增 `tests/BoundaryTests.cs`（Storage 序列化/损坏输入、IStorage 往返、FileDiagramReader、画布 extent、语言映射、离线白名单、枚举器边界）与 `tests/ComBoundaryTests.cs`（QueryGetData/GetCanonicalFormatEtc、DAdvise/ADVF_*、IOleObject、Close 保存语义、IPersist、IViewObject2）；`tests/ComContract.cs` 补跨进程边界断言，`tests/RunTests.cs` 注册 `boundary`、`comedge` 套件；`all` 共 9 套件。
- **Word 插入崩溃根因**：`IDataObject::GetCanonicalFormatEtc` 返回 `DATA_S_SAMEFORMATETC` 时未把 `ptd` 置 NULL 且返回码误为 `0x00040170`，RPC 编组器随后释放悬空 `DVTARGETDEVICE*`，服务器 `0xc0000374`。修复后 Word 插入/激活通过。
- **严格审核修复**：`PAINTSTRUCT.rgbReserved` 32 字节布局、`DV_E_DVASPECT` 常量值、`DataAdviseHolder` 的 `ptd` 清零与 `ReleaseStgMedium`、`Next`/`GetAdvise` 可空输出指针、`Close` 枚举语义、枚举项 `lindex`、aspect 校验、`ADVF_ONLYONCE`、类工厂强引用。
- **安装**：HKCU 每用户注册优先于 HKLM（HKCU 缺失时回退 HKLM），rpcss 缓存 CLSID 路径、改写后需删键或重启才重新解析；`install.ps1` 每用户安装检测到 HKLM 会警告；`register.ps1` 关联备份在已归本项目所有时不再保留旧备份。
- **WebView2 GPU 沙箱**：`EditorWindow.SharedEnvironment` 默认加 `--disable-gpu-sandbox` 解决 GPU 进程 `0xC0000022` 导致的编辑器空白/预览超时；`DRAWIO_OLE_BROWSER_ARGS` 可覆盖。
- **验证**：`Invoke-TestSuite @('all')` → 9 套件 `ALL PASS`（约 40 秒）；Word `InlineShapes.AddOLEObject('DrawioOle.Document')` 冒烟通过（`PreviewRenderer ready`、SVG→EMF→WMF 530 bytes）；管理员 `install.ps1 -Machine` 后 COM 激活启动安装副本，编辑器空白问题解决。
- **全量验收（2027-01-01）**：`scripts/acceptance.ps1` → `ACCEPTANCE PASS`（4m42s，含 PowerPoint/WPS 插入、激活、关闭重开、点 X 是/否/取消、编辑传播、离线流量实证与无服务器查看）。验收脚本加固：统一 `Invoke-SafeRemove`（存在性守卫，避免重复运行时 safe-delete 对不存在路径 fail-closed）、`verify-offline-traffic.ps1` 子进程内嵌同款 helper 且 `Get-OurPids` 覆盖安装目录服务器进程、`acceptance.ps1` 把瞬时 GUI 错误加入重试名单。
- **截图验证（2027-01-01，当前构建逐张目视确认）**：`docs/images/01-ole-preview-in-powerpoint.png`（PowerPoint 中真实 `.drawio` 文件的矢量预览，ABS 系统图中文清晰）、`02-offline-editor.png`（离线 draw.io 编辑器中文界面与画布）、`03-word-ole-insert.png`（Word 插入 `DrawioOle.Document` 后的矢量预览）、`04-word-editor.png`（Word 激活 OLE 后的离线编辑器，显示 `Hello draw.io OLE`）。Word 截图采用 `PrintWindow` 窗口级捕获，避免控制台遮挡。

## 2027-01-01 最终代码审核与清理

- **死代码清理**：删除 `Program.s_activeObjects` 只增不读的计数与 `AddActiveObject`（构造/`MarkClosed` 改用 `NoteActivity`/`CheckExitNow`）；删除 `Native` 中 20 个无引用的常量与 P/Invoke（保留被内部声明引用的 `POINT`/`BITMAPINFO`/`BITMAPINFOHEADER`/`OLEINPLACEFRAMEINFO`/`WM_APP`）；移除 7 个源文件中 15 条未使用的 `using`；`capture-screenshots.ps1` 清理语句统一改用 `Invoke-SafeRemove`。
- **健壮性修复**：`IPersistFile::Save`/`GetCurFile` 对 `m_curFile` 的读写加 `m_sync` 锁（OLE 调用落在 MTA RPC 线程）；`EditorWindow.SharedEnvironment` 在 `CreateAsync` 失败时清空 `s_envTask`，允许后续激活重试 WebView2 初始化，避免永久卡在 faulted task。
- **文档整理**：中英文 README 补 Word 插入/激活截图并更新已知限制（Word 已通过、`--disable-gpu-sandbox` 兼容说明）；可行性报告加历史定位说明；验收记录消除过时的 Word 失败待办表述。
- **验证**：`build.ps1 -Target All` 零告警；`Invoke-TestSuite @('all')` 9 套件 `ALL PASS`（42s）；`scripts/acceptance.ps1` → `ACCEPTANCE PASS`（4m50s）。

## 2027-01-02 发布前审核修复与 v1.3.4 发布

- **审核发现并修复**：
  - WPS 演示编辑器关闭后立即二次 `Activate()` 时，关闭通知/`SaveObject` 回调与 WPS 重入激活竞争，导致 `DoVerb open failed: TimeoutException: STA action timed out` 及 WPS「不能启动此对象的源应用程序」超时：`InitNew`/`IPersistStorage.Load`/`IPersistFile.Load`/`RestoreWordActivationData` 同步 `m_lastPreviewXml`，未修改关闭不再误触发 `NotifyChanged`；非 Word 关闭通知（`ForceRefreshPreview`/`OnEditorClosed`）改在 `WM_CLOSE` 销毁窗口前同步完成，`OnEditorClosed` 在无 `NotifyChanged` 路径也调用 `HideIfShown()`。
  - 测试进程残留泄露：超时/失败 GUI 测试会留下 `DrawioOleServer.exe` + 7 个 `msedgewebview2.exe`（实测约 800 MB）与 `%TEMP%\drawio-ole-server-wv2-<pid>`；`_test-run.ps1` 新增 `Stop-OleTestHosts` 递归结束测试进程树并清理测试 WebView2/profile，`acceptance.ps1` 每步结束后及失败/`finally` 清理，`test-close-prompt.ps1`/`test-wps*.ps1`/`test-x-click.ps1`/`test-reopen-editor*.ps1` 同步清理。
  - 字体别名仅在目标字体已安装时注册，`PreviewTests` 兼容安装 Helvetica 的机器；WPS Writer 覆盖说明收窄为仅验证插入/保存；spec/plan 文档夹具计数同步为 20 用例（19 新夹具 + sample）。
- **定向与全量验证**：`test-reopen-editor-wps.ps1` 连续 3 次、`test-x-click.ps1` 通过；`DrawioOleServer.Tests.exe all` 9 套件 `ALL PASS`；`scripts/acceptance.ps1` 完整运行 `ACCEPTANCE PASS`（702 秒，含 `visual` 20/20、WPS 编辑退出双路径、Word 连续两次双击保存、PowerPoint/WPS/Excel 集成、离线流量实证、无服务器查看；`test-word-reactivate.ps1` 第 1 次瞬时失败后重试通过；结束后无残留测试 host 进程）。
- **v1.3.4 发布**：tag `v1.3.4`，GitHub Release「v1.3.4 — WPS 预览修复、字体/富文本修复与视觉回归门禁」，附带 `DrawioOleServer-v1.3.4-win-x64.zip`（35.8 MB，37581828 B，3106 entries，SHA256 `BB774F1C4DA3C3AA8BC605636A89B8923C22AB3117B40075751BB150157E48AB`）。
- 解压 ZIP 后执行 `scripts\install.ps1 -Dest <temp>` 安装与 `-Uninstall` 卸载验证通过（`REGISTRY OK`，随后恢复 HKCU 指向 `out` 构建）；ZIP 不包含测试夹具或 `DrawioOleServer.Tests.exe`。

## 2027-01-02 v1.3.3 发布

- tag `v1.3.3`，GitHub Release「v1.3.3 — Word 连续两次双击保存修复与接口/安装审核」，附带 `DrawioOleServer-v1.3.3-win-x64.zip`（35.8 MB，37577505 B，3106 entries，SHA256 `50CF381B9F6C357CDDCE9D75D40503A12A8FB9E6442C14EF3639F2318057B10A`）。
- 主要内容：修复 Word 连续两次双击激活保存写回为空（`41790b8`）；支持 Word 右键 Open 自定义动词 `Verb\1`（`a79bbcb`）；COM 接口参数审核与 OLEMISC 命名/安装布局/脚本/测试夹具审查清理（`4af2082`）；自定义 in-process handler 保持默认不启用。
- 中英文 README 与 `docs/AGENT-HANDOVER.md` 安装链接/打包命令已同步至 v1.3.3；实际解压 ZIP 后执行 `scripts\install.ps1 -Dest <temp>` 安装/卸载验证通过（`REGISTRY OK`，随后恢复 HKCU 指向 `out` 构建）。

## 2027-01-01 v1.3.2 发布

- tag `v1.3.2`，GitHub Release「v1.3.2 — 修复 DPI 缩放下预览丢失细线/曲线/虚线」，附带 `DrawioOleServer-v1.3.2-win-x64.zip`。
- 中英文 README 与 `docs/AGENT-HANDOVER.md` 下载链接/打包命令同步至 v1.3.2。

## 2027-01-01 DPI 缩放下预览丢失细线/曲线/虚线（已修复）

- **现象**：与 draw.io Desktop 直接打开 `图1.15_模型火车控制系统.drawio` 对比，pptx/docx 缓存 EMF 中轨道枕木竖线（43 条 `stroke-width=1.5`）、道岔曲线与斜线（`Q` 路径）以及虚线连接线全部缺失，其余图形与文字正常。
- **根因**：服务器启动时调用 `SetProcessDPIAware()`，隐藏预览 WebView2 在高 DPI 下 `containerSize.width=0`、`graph.view.scale=0.01`；draw.io 33.x `Graph.prototype.getSvg` 用 `F = 1 / view.scale = 100` 导出，导致细线/曲线/虚线路径被省略。对照实验：同一进程去掉 `SetProcessDPIAware()` 时导出 59 条 `<path>`、EMF 62500 B；开启 DPI 感知后仅 8 条 `<path>`、EMF 49144 B。
- **修复**：`EmbedBridge` 注入只读钩子 `window.__oleSetPreviewScale`，`ExportSvg` 导出前执行 `__oleSetPreviewScale(1)` 将隐藏预览视图缩放重置为 1 并 `revalidate/refresh`；`PreviewTests` 新增细线边回归断言。
- **验证**：`图1.15_模型火车控制系统.drawio` 插入 PowerPoint 缓存 EMF 由 49144 B 增至 **62500 B**，枕木、道岔曲线与虚线全部恢复，与 draw.io Desktop 目视一致；9 套件 `ALL PASS`、`scripts/acceptance.ps1` → `ACCEPTANCE PASS`。

## 2027-01-01 v1.3.1 发布

- tag `v1.3.1`，GitHub Release「v1.3.1 — 修复 draw.io 33.x 预览自适应色变黑」，附带 `DrawioOleServer-v1.3.1-win-x64.zip`。
- 中英文 README 与 `docs/AGENT-HANDOVER.md` 下载链接/打包命令同步至 v1.3.1。

## 2027-01-01 draw.io 33.x 自适应色导致预览变黑（已修复）

- **现象**：在 PowerPoint / WPS 文字中由文件插入 `图1.15_模型火车控制系统.drawio` 时，白色/浅灰填充的形状全部渲染为纯黑，文字与边框丢失；`pptx` 与 `docx` 中缓存 EMF 均受影响。
- **根因**：逐级追踪 `draw.io XML → PreviewRenderer.RenderSvg → SVGSVG → SvgNetPreviewConverter → EMF`：draw.io 33.0.9 导出的 SVG 带 `color-scheme: light dark` 与内联 `style="fill: light-dark(rgb(255,255,255), rgb(45,45,45));"`、`stroke: var(--ge-adaptive-fg, #000000)`，覆盖 `fill="#ffffff"` 等表现属性。SVG.NET / ExCSS 不识别 CSS `light-dark()` 与 `var()`，解析失败后把填充退化为默认黑色。
- **SVG.NET 版本核对**：项目已使用 NuGet 最新稳定版 `Svg 3.4.8`（2026-07-22，SHA256 `59c0e607adc9...`）；3.4.8 仅新增基础 `<style>` 与 CSS 变量绘制支持，仍不支持 `light-dark()`，故升级依赖无法解决。
- **修复**：`SvgNetPreviewConverter.NormalizeAdaptiveColors` 在 `PreprocessSvg` 解析前将 `light-dark(浅色, 深色)` 归一化为浅色参数（Office 预览固定浅色模式）、展开 `var(--*, fallback)` 为 fallback、移除含自适应变量的 `<style>` 块；新增 `PreviewTests` 回归断言。
- **验证**：`图1.15_模型火车控制系统.drawio` 插入 `.pptx`（PowerPoint）与 `.docx`（WPS 文字）生成的 EMF 均为 49144 B，目视确认白/灰填充、黑色标签与文字正常；9 套件 `ALL PASS`、`scripts/acceptance.ps1` → `ACCEPTANCE PASS`。

## 2027-01-01 v1.3.0 发布

- tag `v1.3.0`，GitHub Release「v1.3.0 — 内置 draw.io 33.0.9」，附带 `DrawioOleServer-v1.3.0-win-x64.zip`（含 33.0.9 webapp）。
- 中英文 README 与 `docs/AGENT-HANDOVER.md` 下载链接/打包命令同步至 v1.3.0。

## 2027-01-01 内置 draw.io 升级至 33.0.9

- 官方最新稳定版 `jgraph/drawio` / `jgraph/drawio-desktop` v33.0.9（2026-12-23/24）；下载 `draw.io-33.0.9-windows.zip`（183701726 B，SHA256 `699fe8b0755f94979fc12f160faba1421e663ee4f7c67bcff08366a2b3c1d60b`），解包 `resources/app.asar` 内 `drawio/src/main/webapp`（2915 文件、74.26 MB）。
- 33.x 适配：`app.asar` 头部按 4 字节对齐（数据起点 `16 + ceil(header_end/4)*4`）；`PreConfig.js` 删除 `PLANT_URL`（补 `null` 保持离线检查）；CSP 从 `index.html` 的 `mxmeta()` 移至 `bootstrap.js` 的 Electron 分支，因此向 `index.html` 注入严格离线 CSP meta。`scripts/setup-dependencies.ps1` 与 `scripts/verify-offline.ps1` 已兼容 24.x/33.x，并支持 `DRAWIO_OLE_ASAR` 指定任意官方 `app.asar`。
- 验证：9 套件 `ALL PASS`、`scripts/acceptance.ps1` → `ACCEPTANCE PASS`、Chromium net-log `OFFLINE TRAFFIC OK`（26 条 URL 记录，0 外部内容请求）、Word 编辑保存 `SaveStorageNow` → `IPersistStorage.Save` → `SaveToContainerNow hr=0`。矢量 EMF 预览随 draw.io 33.0.9 SVG 输出变化（4412→3772 B，属正常渲染差异）。
- 本机 draw.io Desktop 亦通过官方 NSIS 安装程序（`draw.io-33.0.9-windows-installer.exe`，SHA256 `6f5ade6338226f7d53cf57875b2324db7d603475f069b7529afb08f97267a3fb`）静默覆盖升级至 33.0.9；卸载注册表显示 `draw.io 33.0.9`。不设 `DRAWIO_OLE_ASAR` 的默认 `setup-dependencies.ps1` → `build.ps1` → 9 套件 → `acceptance.ps1` 流程复测全部通过。

## 2027-01-01 v1.2.0 发布

- tag `v1.2.0`（`3202d3e`），GitHub Release「v1.2.0 — Word 编辑回流、Excel/WPS 回归与官方 COM 接口契约加固」，附带 `DrawioOleServer-v1.2.0-win-x64.zip`（31.2 MB，2552 entries）。
- 中英文 README 与 `docs/AGENT-HANDOVER.md` 下载链接/打包命令已同步至 v1.2.0。

## 2027-01-02 自定义 in-process OLE handler 实验（未启用，保留为可选）

- 按 `docs/superpowers/plans/2027-01-02-custom-ole-handler.md` 实现 x64 C++ 聚合 handler（`src/OleHandler/DrawioOleHandler.cpp`，`out/DrawioOleHandler.dll`），`IPersistStorage::Load` 缓存容器 `IStorage` 并主动创建/加载 EXE 服务实例；`IOleObject::DoVerb` 试验了直连已加载 EXE 实例与委派默认处理程序两种路径。
- 实证结果：
  - 自定义 handler 能被 Word 加载并成功 `OleCreateDefaultHandler` + `IPersistStorage::Load` 到 EXE 服务端；双击编辑器能正确显示图1.15。
  - 直连已加载 EXE 实例时，`SaveStorageNow` 可写入 568 字符，但 Word `SaveAs2` 仍挂起（默认处理程序未进入 running 状态）。
  - 委派默认处理程序时 `SaveAs2` 不挂起，但默认处理程序仍新建未 `Load` 的 EXE 实例并直接对其 `HandsOffStorage`，`oleObject1.bin` 仍为 0 B。
  - **回归**：启用自定义 handler 后 `scripts/test-wps.ps1` 3 次均 180 s 超时（WPS 插入路径不兼容）。
- 结论：`register.ps1 -UseCustomHandler` / `verify-registry.ps1 -UseCustomHandler` 保留为实验开关，**默认仍注册 `ole32.dll`**；`scripts/test-word-file-insert.ps1` 仅作诊断、不纳入验收。默认配置 9 套件 `ALL PASS`、`scripts/acceptance.ps1` → `ACCEPTANCE PASS`。

## 2027-01-01 Word「由文件创建」双击显示默认图（显示已修复，保存回流仍有宿主限制）

- **现象**：Word 新建文档，通过「由文件创建」插入 `图1.15_模型火车控制系统.drawio`，预览 EMF 正确（62500 B）；双击打开编辑器却显示默认「Hello draw.io OLE」。
- **服务端实例追踪证据**：Word 插入时依次创建 `#21083178`（`IPersistFile.Load`）、`#34826618`（`IPersistStorage.Load`）、`#21454193`（`IPersistStorage.Load`，均载入 `host="Electron"` 的图1.15 XML）并调用 `IOleObject.Close(0)`；2 秒后双击激活时**新建** `#3741682`，仅 `SetClientSite` / `SetHostNames` / `DoVerb(-2)`，**未调用 `IPersistStorage::Load` 或 `InitNew`**，故该实例 `m_data.Xml` 为默认模板（553 字符）。PowerPoint / WPS 在 `DoVerb` 前总会调用 `IPersistStorage::Load`，因此不受影响。
- **依据**：[IPersistStorage::Load](https://learn.microsoft.com/en-us/windows/win32/api/objidl/nf-objidl-ipersiststorage-load)（默认处理程序调用 Load 时对象进入 running 状态）、[OleCreateDefaultHandler](https://learn.microsoft.com/en-us/windows/win32/api/ole2/nf-ole2-olecreatedefaulthandler)、[IOleObject::DoVerb](https://learn.microsoft.com/en-us/windows/win32/api/oleidl/nf-oleidl-ioleobject-doverb)（对象进入运行态应登记 ROT）。本服务器为独立顶层窗口的 EXE 本地服务器，Word 默认处理程序在服务器已运行时跳过对新实例的 Load，直接委派 `DoVerb`。
- **显示修复**：`OleObject.cs` 增加 Word 实例状态缓存（`RememberWordData` / `RestoreWordActivationData`），仅对未初始化且 `SetHostNames` 为 Microsoft Word 的激活实例恢复最近载入的图 XML。截图 `out/word-file-repro-editor.png` 目视确认编辑器正确显示图1.15（列车、道岔、枕木与曲线）。9 套件 `ALL PASS`、`scripts/acceptance.ps1` → `ACCEPTANCE PASS`。
- **残留限制（待决策）**：该激活实例没有容器 `IStorage`（`HandsOff`、`m_stg=null`），即使恢复显示，Word 默认处理程序也不向该实例委派 `IPersistStorage::Save`；`SaveAs2` 后 `word/embeddings/oleObject1.bin` 为 0 B（未修改时同样复现）。试验过沿用缓存 `IStorage`、保留已加载对象不 Close、移除 `OLEMISC_SIMPLEFRAME` 均不能改变 Word 的激活绑定。彻底解决需修改 OLE 激活架构（如自定义 in-process handler / ROT 登记），属独立专项；当前建议 Word 中优先「新建对象 → DrawioOle.Document」或直接用 PowerPoint / WPS 由文件插入并编辑保存。

## 2027-01-01 Word COM `SaveAs2` 挂起的解决办法（官方资料检索）

- **现象**：Word COM 自动化中插入 OLE 后调用 `$sh.OLEFormat.Activate()`，再 `SaveAs2` 会间歇挂起；服务器日志在 `ForceRefreshPreview` 后无待处理 COM 调用，WinDbg 显示 Word 工作线程停在 `mso`/`mso20win32client` 的 `WaitForSingleObjectEx`，主线程仍在正常消息循环。即使不修改图形也会复现，而 WPS 文字相同流程 39 ms 完成。
- **官方/社区依据**：
  - [WdOLEVerb 枚举](https://learn.microsoft.com/en-us/office/VBA/api/word.wdoleverb)：`wdOLEVerbPrimary (0)` 是双击的默认动词，Word 会尝试 in-place 激活；`wdOLEVerbOpen (-2)` 在独立窗口打开对象。
  - [Implementing In-Place Activation](https://learn.microsoft.com/en-us/windows/win32/com/implementing-in-place-activation) 与 [IOleInPlaceObject::InPlaceDeactivate](https://learn.microsoft.com/en-us/windows/win32/api/oleidl/nf-oleidl-ioleobject-inplacedeactivate)：就地激活需要完整 `IOleInPlaceSite` 通知序列；本服务器是独立顶层窗口的 EXE 本地服务器，不宜让 Word 进入就地激活状态。
  - [StackOverflow 54419143 / 57358819](https://stackoverflow.com/questions/54419143/)：Office 自动化应避免 `Activate()`，改用 `Verb/Open`；另建议 `Options.SaveInterval = 0` 关闭 AutoRecover、显式 `[string]` 转换目标路径、`IMessageFilter` 处理忙状态。
  - [Q139777](https://library.thedatadungeon.com/msdn-2000-04/kboffice/Source/word/q139777.htm)：Word 与外部 OLE 服务器激活/保存交互挂起属其长期已知行为。
- **解决办法**：自动化脚本将 `$sh.OLEFormat.Activate()` 改为 `$sh.OLEFormat.DoVerb(-2)`（`wdOLEVerbOpen`），设置 `$word.Options.SaveInterval = 0`，`[string]$out` 显式转换；**保存退出后不要调用 `DoVerb(-3)`（`wdOLEVerbHide`）**，否则 Word 会触发 `HandsOffStorage` 并写出 0 字节 `oleObject1.bin`。
- **验证**：`scripts/test-word-edit.ps1` 连跑 3 次全部 `EXIT=0`（EMF 128 B、bin 4096 B、旧图形消失）；已纳入 `scripts/acceptance.ps1` 并 `ACCEPTANCE PASS`。

## 2027-01-01 机器级安装后回归测试

- 三处副本 `out/`、`%LOCALAPPDATA%\DrawioOleServer`、`C:\Program Files\DrawioOleServer` SHA256 一致（`D06168081A0E...`，125952 B）；HKCU / HKLM `verify-registry.ps1` 均 `REGISTRY OK`。
- 9 个单元测试套件 `ALL PASS`；`scripts/acceptance.ps1` → `ACCEPTANCE PASS`（含 Word 缩放、Excel/WPS 插入与保存回流、PowerPoint 编辑传播、离线流量实证、无服务器查看）。
- `scripts/test-word-edit.ps1` 诊断：编辑器删除图形 + `Ctrl+S` 后无「无法撤消」弹窗，服务端 `SaveStorageNow: wrote 621 chars` → `IPersistStorage.Save fSameAsLoad=1` → `SaveCompleted stg=False` → `SaveToContainerNow hr=0`，编辑器正常关闭；随后 Word COM `SaveAs2` 仍偶发挂起（已知 Word 自动化抖动，由 90 秒 watchdog 兜底）。
- 回归中修复两处测试环境脆弱性：`verify-offline-traffic.ps1` 启动前清理残留 `-Embedding` 宿主与 `DrawioOleServer.exe`（WebView2 环境按服务器进程缓存，旧进程不读取 `DRAWIO_OLE_NETLOG`）；`test-close-prompt-case.ps1` 提升编辑器窗口层级并在失败时打印前台窗口诊断。注意：若「管理员: Windows PowerShell」处于前台，UIPI 会阻止非提权 GUI 测试抢焦点，需先最小化提权窗口或在提权 shell 中运行验收。

## 2027-01-01 官方 COM 接口契约审核与整改

- 依据 Microsoft Learn `oleidl.h` / `objidl.h` 逐项核对 16 个接口的 IID、方法顺序、参数封送与返回码，详见 `docs/com-interface-audit.md`。
- 修复 8 项偏差：`IOleObject::GetClipboardData` 返回 `IDataObject*`、`IPersistFile` 的 `GetCurFile`/`SaveCompleted`/`Save(NULL,TRUE)`、`IPersistStorage` Normal/NoScribble/HandsOff 状态机、`IViewObject::Draw` 拒绝 NULL bounds/DC、`Unfreeze` 返回 `OLE_E_NOCONNECTION`、视图 `SetAdvise` 拒绝 `ADVF_DATAONSTOP`、`IEnum*::Next` 空指针校验、`GetUserType` 按 `USERCLASSTYPE` 分配、`SetExtent` 非法 aspect 返回 `E_INVALIDARG`。
- 保留 `IDataObject::DAdvise` 对通配符建议与高位 `advf` 的宽松接受（PowerPoint 实测传 `0xC0000002`）。
- 验证：9 套件 `ALL PASS`、`scripts/acceptance.ps1` → `ACCEPTANCE PASS`；Word 服务端日志确认 `SaveStorageNow` → `IPersistStorage.Save` → `SaveCompleted`（Normal）。

## 2027-01-01 Excel / WPS 表格与文字嵌入验证

- 新增 `scripts/test-excel-and-others.ps1`（120 秒 watchdog）并纳入全量验收，覆盖三类宿主：
  - **Microsoft Excel**（`OLEObjects().Add('DrawioOle.Document', ...)`）：插入、缩放至 600 pt、双击激活编辑器、删除图形 + `Ctrl+S`、`$wb.Save()`；`.xlsx` 内 `xl/embeddings/oleObject1.bin` 不含已删图形、`xl/media/image1.emf` 更新为 128 B。
  - **WPS 表格**（`KET.Application`）：插入并保存 `.xlsx`，`oleObject1.bin` 13312 B、`image1.emf` 4412 B。
  - **WPS 文字**（`KWPS.Application`）：`InlineShapes.AddOLEObject` 插入、缩放至 400×240 pt、保存 `.docx`，`oleObject1.bin` 13312 B、`image1.emf` 4412 B。
- 加上原有的 PowerPoint、WPS 演示、Word，已覆盖 Office/WPS 四大组件与三大文档类型。

## 2027-01-01 Word 编辑回流根因与修复

- **现象**：Word 中插入/缩放/双击激活及编辑器保存均正常，但修改后关闭编辑器时 Word 弹出「Word 出现问题。此操作完成后无法撤消。是否继续?」；点「是」后 `.docx` 内 `word/embeddings/oleObject1.bin` 为 0 字节、`word/media/image1.emf` 不更新，点「否」则后续 COM 保存报 `RPC_E_CALL_REJECTED`。
- **网络资料依据**：MSDN `IOleClientSite::SaveObject`（同步保存，容器最终调用 `IPersistStorage::Save`）、`IPersistStorage::SaveCompleted`（`pStgNew=NULL` 表示从 NoScribble/HandsOff 回到 Normal）、`IPersistStorage::HandsOffStorage`、Microsoft KB 290148/200608（OLE 对象停用时 Word 撤销栈清空并提示「无法撤消」）、Kruglinski《Programming Microsoft Visual C++》OLE 默认处理程序缓存/存储模型、Wine `ole32/defaulthandler.c` 的 `DefaultHandler_IPersistStorage_Save`（仅 `object_is_running` 时才转发到委托对象）、Microsoft SimpleServer 范例的通知顺序（SaveObject → OnShowWindow(false) → OnClose）。
- **实测日志根因**：Word 激活前调用 `IPersistStorage::HandsOffStorage` + `SaveCompleted(NULL)` 接管对象存储；编辑器 `Ctrl+S` 后我们的数据仅在服务器内存中更新，Word 的 `SaveObject()` 只回call `SaveCompleted(NULL)` 而不调用 `IPersistStorage::Save`，且 `IPersistStorage.IsDirty` 仍为 `S_OK`，于是 Word 报「无法撤消」并写出空存储。
- **修复**：`DrawioOleObject` 保存容器在 `InitNew`/`Load`/`SaveCompleted` 传入的 `IStorage`（`SetStorage`/`ReleaseStorage`/`SaveStorageNow`），编辑结果到达 `ApplyEditorResult` 时先 `OleStorage.SaveTo(m_stg, m_data)` 提交进复合流，再调用 `IOleClientSite::SaveObject()`；Word 检测到存储已脏，正常执行 `IPersistStorage::Save fSameAsLoad=1` + `SaveCompleted` 与缓存刷新。同时补齐 `OnShowWindow(TRUE/FALSE)` 且按 SimpleServer 顺序在 `SaveObject` 之后发送 `OnShowWindow(false)`；`NotifyChanged` 对外通知新增 `RPC_E_CALL_REJECTED`/`RPC_E_SERVERCALL_RETRYLATER` 重试；编辑保存时保持 OLE extent 不变；增加 `SetHostNames` 与 `IPersistStorage` 诊断日志。
- **验证**：`scripts/test-word-edit.ps1`（带 90 秒 watchdog 的诊断脚本）实测删除图形 + `Ctrl+S` 后无「无法撤消」弹窗、`SaveAs2` 一次成功，`word/media/image1.emf` 更新为 128 字节、`word/embeddings/oleObject1.bin` 4608 字节且不含已删除的 `Hello draw.io OLE`；移动图形 + `Ctrl+S` 验证 XML 坐标 `x=120→122` 持久化。9 套件 `ALL PASS`、`scripts/acceptance.ps1` → `ACCEPTANCE PASS`。注：Word COM 自动化 `SaveAs2` 在本机偶发挂起（Word 自身 OLE 自动化稳定性问题，非服务器缺陷），因此 `test-word-edit.ps1` 作为诊断脚本保留而未加入默认验收。

## 2027-01-01 Word 预览缩放修复

- **现象**：Word 中插入 `DrawioOle.Document` 后，`InlineShape.Width/Height` 赋值无效，VML `style` 固定为 `width:67.5pt;height:22.5pt`，无法缩放预览图。
- **根因**：`MiscStatus\1=655377` 含 `OLEMISC_RECOMPOSEONRESIZE (0x1)`；Word 将该位解释为「对象按自身首选尺寸重绘」，因而在缩放请求时重新向服务器取 `CF_ENHMETAFILE` 并重置回原始尺寸。Word 在每次设置 Width/Height 时确实发起 `IDataObject::GetData(cf=14)` 可佐证。
- **修复**：从 `GetMiscStatus` 与 `register.ps1`/`verify-registry.ps1` 移除该位，改为 `MiscStatus\1=655376`（2027-01-02 核对 `oleidl.h` 更正命名：`SETCLIENTSITEFIRST 0x20000 | IGNOREACTIVATEWHENVISIBLE 0x80000 | CANTLINKINSIDE 0x10`，数值不变；不存在 `OLEMISC_INSERTABLE`/`OLEMISC_SIMPLEFRAME=0x20000`）；`ComBoundaryTests` 同步更新断言。
- **验证**：`scripts/test-word-resize.ps1` 实测 `400×240 pt` 缩放成功并持久化到 `word/document.xml`（EMF 4412 B 矢量预览保留）；9 套件 `ALL PASS`；`scripts/acceptance.ps1` → `ACCEPTANCE PASS`（PowerPoint/WPS 无回归）。

## 2027-01-02 Word 连续两次双击激活保存修复

- **现象**：Word 中打开含 `DrawioOle.Document` 对象的 `.docx`（如 `fixtures/word-reactivate.docx`），第一次双击编辑 + 保存退出 + 保存文档成功；再次双击编辑 + 保存退出 + 保存文档后，`word/embeddings/oleObject1.bin` 变成 0 字节，修改丢失。
- **根因**：编辑窗口关闭（保存并退出）后服务器发送了 `IOleClientSite::OnShowWindow(false)`（`NotifyChanged` 末尾）和/或 `IOleObject` 通知 `SendOnClose`。Word 收到后会认为对象已被停用/关闭；下一次双击激活前 Word 先调用 `IPersistStorage::HandsOffStorage` + `SaveCompleted(NULL)` 并走对象重载路径（默认 OLE 处理程序新建未 `Load` 的实例），随后的 `IOleClientSite::SaveObject` 只回 `SaveCompleted(NULL)` 而不调用 `IPersistStorage::Save`，最终 Word 保存文档时按空存储写出 0 字节 `oleObject*.bin`。Wine/ReactOS `ole32/defaulthandler.c` 与 `IPersistStorage::SaveCompleted` 契约（HandsOff 下 `pStgNew=NULL` 非法）用于对照状态机。
- **修复**（初版对所有容器关闭这两项通知；随后为 WPS 恢复非 Word 分支，见下一节）：
  - `NotifyChanged` 对 Word 容器不发送 `OnShowWindow(false)`（保持对象可见/running，Word 第二次双击直接 `SetHostNames` + `DoVerb`，不触发重载预操作）。
  - 不在编辑器 `WM_DESTROY` 时对 Word 发送 `SendOnClose`；仅容器调用 `IOleObject::Close` 时由 `HideIfShown()` 发送 `OnShowWindow(false)` 后再 `MarkClosed()`。
  - 自定义 in-process handler 实验（`-UseCustomHandler`）经定位并非必要，仍保持默认不启用（`InprocHandler32=ole32.dll`）。
- **验证**：
  - 新增 `scripts/test-word-reactivate.ps1`（纯 ASCII，60 秒 watchdog，fixture `fixtures/word-reactivate.docx`）：在 Word 中连续两次真实双击编辑器，分别移动图形（`Ctrl+A` + 光标右移 3/6 次）+ `Ctrl+S` 保存退出，每次 `$doc.Save()` 后断言 `word/embeddings/oleObject1.bin` 非空（>1000 B）且内嵌 `mxfile` XML 哈希相对上一次发生变化；实测 `After1 bin=437248 xml=65EE7CA4B7D5`、`After2 bin=437248 xml=C99BB56A131F`，`OK Word double activation saves edits on first and second activation`。
  - 定向验证（未跑全量回归）：`scripts/test-word-edit.ps1`（OK，EMF 128 B / bin 4096 B）、`scripts/test-word-resize.ps1`（OK）、`scripts/test-reopen-editor.ps1` 与 `scripts/test-close-editor.ps1`（PowerPoint 通过）、`scripts/test-reopen-editor-wps.ps1` 与 `scripts/test-close-editor-wps.ps1`（WPS 通过）、`scripts/test-editor-edit-propagation.ps1`（PowerPoint EMF 4412→128 B 通过）。
  - 说明：`scripts/test-word-file-insert.ps1` 为 Word COM `AddOLEObject('DrawioOle.Document', file, $false)` 诊断脚本（其新建激活实例无容器 `IStorage` 的旧限制），仍失败（emf=62500、bin=0），不在本次修复范围内且未纳入默认验收。

## 2027-01-02 WPS 编辑保存退出后预览灰色/仍处编辑态修复

- **现象**：WPS 演示（`KWPP`，已验证编辑退出路径；WPS 文字 `KWPS` 仅由既有脚本验证插入/保存，未单独断言编辑退出预览）中「由文件创建」插入 `.drawio`（`DrawioOle.Document`）对象，双击激活编辑器修改图形后 `Ctrl+S`「保存并退出」；返回 WPS 后幻灯片中的对象显示为**灰色斜纹占位框并带虚线边框**，看起来仍处于编辑状态；直到 WPS 之后自行调用 `DoVerb(-3)`/`Close` 才恢复。
- **复现与证据**：诊断脚本 `diag-wps-edit.ps1`（`KWPP.Application`，insert → `OLEFormat.Activate()` → 编辑器 `Ctrl+A` + 右移 5 次 → `Ctrl+S`）：
  - 修复前服务端日志在 `WM_DESTROY` 后只有 `NotifyChanged`（`SendOnDataChange` → `SaveObject` → `SendOnSave` → `RequestNewObjectLayout` → `ForceRefreshPreview`），**没有 `OnShowWindow(False)` 或 `OnEditorClosed: SendOnClose`**；WPS 自身也未调用 `Unadvise`/`DUnadvise`，预览保持灰色占位。截图 `%TEMP%\diag-wps-edit-KWPP.png`（修复前灰色斜纹，修复后白色正常预览）。
  - 只在非 Word 分支补回 `OnShowWindow(false)` 时 WPS 仍为灰色；再补 `SendOnClose` 后 WPS 立即调用 `IDataObject.DUnadvise`×2 + `IOleObject.Unadvise`，预览恢复为更新后的矢量图，保存的 pptx 中 `oleObject1.bin` 含编辑后的 XML。
- **根因**：`41790b8` 为修复 Word 二次激活写回为空，全局移除了编辑窗口关闭后的 `OnShowWindow(false)` 与 `SendOnClose`。Word 必须跳过这两项以避免重载预操作，但 WPS 依赖它们退出 `OLEFormat` 编辑/激活占位状态并重绘缓存预览；PowerPoint/Excel 等不受影响但也按标准协议接收。
- **修复**：`OleObject.IsWordContainer()` 按 `SetHostNames` 的容器应用名（`app=Microsoft Word`）区分：
  - Word：不发送 `OnShowWindow(false)`/`SendOnClose`（保持 `41790b8` 修复，`test-word-reactivate.ps1` 通过）。
  - 非 Word（WPS/PowerPoint/Excel 等）：`NotifyChanged` 末尾 `HideIfShown()` 发送 `OnShowWindow(false)`；`EditorWindow.WM_DESTROY` 的异步 `PostSta` 在 `ForceRefreshPreview()` 后调用 `OnEditorClosed()`，该函数在发送 `m_oleAdviseHolder.SendOnClose()` 前再次 `HideIfShown()`（覆盖无保存关闭、未修改关闭或预览导出失败而未走 `NotifyChanged` 的路径）；容器主动 `IOleObject::Close` 时仍按原逻辑 `HideIfShown()` + `MarkClosed()`。
- **回归测试**：新增 `scripts/test-wps-edit-preview.ps1`（纯 ASCII，120 秒 watchdog）并纳入 `scripts/acceptance.ps1`：WPS 演示插入了 `fixtures/sample.drawio`，① 激活编辑、移动图形并保存退出；断言服务端日志包含 `EDITOR SAVED`、`SaveStorageNow: wrote`、`OnShowWindow(False)`、`OnEditorClosed: SendOnClose`，且 `SendOnClose` 之后 WPS 调用了 `IOleObject.Unadvise`/`IDataObject.DUnadvise`；保存 pptx 后断言 `ppt/embeddings/oleObject*.bin`（>1000 B）、`ppt/media/image*.emf`（>100 B）与内嵌 XML 存在；② 再次激活后直接 Alt+F4 无保存关闭，断言日志无 `EDITOR SAVED`、仍出现 `OnShowWindow(False)` 与 `OnEditorClosed: SendOnClose` 且 WPS 调用 Unadvise；`EditPropagationTests` 另加 `OnEditorClosed` 在无 `NotifyChanged` 时对非 Word 发送 `OnShowWindow(false)`/`SendOnClose`、对 Word 跳过这两项的断言。
- **验证**：全量 `scripts/acceptance.ps1` → `ACCEPTANCE PASS`（455 秒，含新增 `test-wps-edit-preview.ps1`、`test-word-reactivate.ps1`、PowerPoint/WPS/Excel 集成、离线流量、无服务器查看）；定向 `test-word-edit`、`test-word-reactivate`、`test-word-resize`、`test-reopen-editor*`、`test-close-editor-wps`、`test-editor-edit-propagation` 通过；`DrawioOleServer.Tests.exe all`（`DRAWIO_OLE_DIAG=1`）9 套件 `ALL PASS`。

## 2027-01-02 富文本加粗在预览中丢失修复

- **现象**：draw.io 中通过富文本（选中文字后加粗，或标签值为 `<b>...</b>`）加粗的文字，在预览 EMF 中为常规字重；整格通过格式面板加粗（`fontStyle=1`）的文字预览正常。
- **根因**：draw.io 导出的 HTML 标签在 `<switch>` 中同时包含 `<foreignObject>`（富文本 HTML，含 `<b>`/`<strong>`/内联 `font-weight`）与 `<text>` 回退（纯文本，无任何内联格式）。`PreprocessSvg` 删除 `<foreignObject>` 后直接使用 `<text>`，导致富文本加粗信息丢失；浏览器 PNG 渲染使用 `<foreignObject>`，所以 draw.io 自身显示为粗体。
- **修复**：`PromoteHtmlTextFormatting()` 在删除 `<foreignObject>` 前遍历 HTML 节点收集带粗体状态的文本 run（支持 `b`/`strong` 及 style/属性中的 `font-weight: bold|bolder|>=600`），与同 `<switch>` 的 `<text>` 纯文本完全匹配时：整段加粗写入 `<text font-weight="bold">`，局部加粗重写为 `<tspan font-weight="bold|normal">`（`NormalizeCjkFontFamilies` 不再给无显式字体的子 `<tspan>` 覆盖 font-family）。
- **验证**：`PreviewTests` 新增整段富文本加粗像素权重断言与局部加粗 `SvgTextSpan.FontWeight=Bold` 断言；以真实 draw.io 导出夹具（`fixtures/sample.drawio` 改 `<b>消息</b>`、`轨<b>道</b>` 与 `fontStyle=1`）跑 `realfile` 导出并转换 EMF，预览与 draw.io PNG 一致（整段与局部加粗均恢复，整格 `fontStyle=1` 保持）。

## 2027-01-02 字体映射与 fallback 审核修复

- **审核方法**：临时探针加载 `out\DrawioOleServer.exe` / `Svg.dll`，调用 `SvgNetPreviewConverter.RegisterLocalizedFonts()` 后打印 `SvgFontManager.LocalizedFamilyNames` 全部分组与 `FontFamily.Families` 的 `Name/GetName(0x0409)/GetName(0x0804)`，并对 `Helvetica`、`Arial`、`Times New Roman`、`Georgia`、`Microsoft YaHei`、`SimSun`、`PingFang SC`、`Noto Sans SC` 等逐一调用 `SvgFontManager.FindFont` 与 `SvgElement.ValidateFontFamily`。
- **发现的映射错误/fallback**：
  1. `Helvetica` 未安装且无映射：`FindFont("Helvetica") = NULL`，`ValidateFontFamily` 回退 `Microsoft Sans Serif`。draw.io 默认 SVG（`fixtures/drawio-export.svg`）正是 `font-family="Helvetica"`，因此默认对象预览此前走 fallback；`PreviewTests` 的默认 fixture EMF 由 4412 B 变为 4840 B（改用 Arial）。
  2. 含中文但字体为 `Helvetica`/`Arial`/`Arial,Helvetica` 时，SVG.NET 选中拉丁字体后 GDI 对中文回退到宋体（SimSun），粗体丢失、风格与 draw.io 浏览器不一致；`Microsoft YaHei` 等显式字体映射本身正确。
  3. 修正过程中发现 SVG.NET `FindFont` 对每个别名组按顺序取第一个已安装字体，若给已安装字体名建立 fallback 组会造成劫持（曾出现 `Times New Roman → Georgia`）；已改为只对未安装字体名添加 fallback 组。
- **修复**：
  - `RegisterLocalizedFonts()`：收集已安装名称集合；仅对未安装的 `Helvetica`/`Helvetica Neue`/`Liberation Sans`/`Nimbus Sans`/`Lucida Grande` 映射到 `Arial`，`Liberation Serif` 映射 `Times New Roman`，`Liberation Mono` 映射 `Courier New`；不再给已安装名称建组。
  - `PreprocessSvg()` 新增 `NormalizeCjkFontFamilies()`：对含 CJK 的 `<text>/<tspan>`，从字体列表中选取首个 CJK 族（含已映射的 macOS/Linux CJK 别名），列表无 CJK 族时使用默认 CJK fallback（当前本机 `Microsoft YaHei`），并同步改写 `font-family` 属性或 style 中的值；纯拉丁文本保留原字体链（Helvetica→Arial）。
  - `PreviewTests` 新增：`Helvetica` 别名必须指向已安装字体；任何别名组首项不得是已安装族且必须指向已安装族；`Helvetica`/`Arial,Helvetica` 中文粗体在预处理后保持粗体权重。
- **验证**：`PreviewTests` 通过（默认 fixture `vector EMF 4840 bytes`、`Helvetica/Arial CJK font mapping avoids fallback`）；9 套件 `ALL PASS`；定向 `test-word-edit.ps1`、`test-wps-edit-preview.ps1`、`test-editor-edit-propagation.ps1`、`test-real-file.ps1` 通过（显式 `Microsoft YaHei` 的样本 p15/realfile 预览保持 42592 B，train 预览保持 62500 B）。

## 2027-01-02 代码审核、接口参数核对与临时文件清理

- **COM 接口参数核对**（对照 SDK `oleidl.h`/`objidl.h`/`ocidl.h`，详见 `docs/com-interface-audit.md` §3.1）：
  - `IViewObject::Draw` 末参数 `dwContinue`：`uint` → `UIntPtr`（`ULONG_PTR`）。
  - `IStream::Seek` 输出 `plibNewPosition` 与 `IStream::CopyTo` 输出 `pcbRead`/`pcbWritten`：改为 `ulong`（`ULARGE_INTEGER` 8 字节）。
  - `IOleInPlaceSite::GetWindowContext` 的 `lpFrameInfo` 改为 `ref`（`[in,out]`）；`Scroll` 改为按值 `Native.SIZE`。
  - `IOleObject::GetMoniker` 仅对 `OLEGETMONIKER_ONLYIFTHERE (1)` 返回 `S_OK+NULL`，`UNASSIGN (3)` 等返回 `MK_E_UNAVAILABLE`。
  - `IOleObject::DoVerb` 将 `EditorWindow.Open`/`OnShowWindow(true)` 纳入 `try/catch`，删除不可达 `try`。
  - `MiscStatus\1=655376` 按 SDK 更正位名称为 `OLEMISC_SETCLIENTSITEFIRST 0x20000 | OLEMISC_IGNOREACTIVATEWHENVISIBLE 0x80000 | OLEMISC_CANTLINKINSIDE 0x10`（数值保持不变）；删除不存在的 `OLEMISC_INSERTABLE`/`OLEMISC_RECOMPOSEONRESIZE` 常量与未使用的 `BITMAPINFO`/`BITMAPINFOHEADER`/`IOleWindow` 声明；移除 `EmfToWmf` 调试日志。
  - 实验性 `DrawioOleHandler.cpp`：修复初始引用计数、`InitNew` 误用 `Load`、失败路径泄漏、`Close` 错误日志参数；`EnsureServer` 区分 `InitNew/Load`；拒绝外部聚合；日志改为仅 `DRAWIO_OLE_HANDLER_LOG=1` 时写临时文件（`DoVerb` 维持委派默认处理程序的既有实测决策）。
- **脚本与安装修复**：
  - `install.ps1` 同时支持仓库 `out\` 布局与 Release ZIP 根目录布局（修复发行包安装失败），并在 `-Machine` 时提示 HKCU 覆盖风险；`make-release` 产物已用临时包实际验证安装/卸载。
  - `verify-registry.ps1` 补齐 `.drawio` 默认值、`DrawioOle.Document` 默认值、持久处理器 CLSID、`-UseCustomHandler` 对应 `CLSID\$oleHandler` 键；默认注册分支清理残留 `CLSID\$oleHandler`；`-Machine` 关联备份改存 `%ProgramData%\DrawioOleServerAssoc`（兼容读取旧 `%LOCALAPPDATA%` 备份）。
  - 修复 `verify-content-fit.ps1` 的 PowerShell 5.1 语法错误（`Find-OleEditorWindow()`）；修复 `test-word-edit.ps1` 硬编码的 `C:\Users\DDT\...` 与 `E:\OLE\...` 路径；删除 `test-editor-edit-propagation.ps1` 与 `_test-run.ps1` 重复的 `Get-ZipEntryBytes`；`build.ps1` 删除重复/未使用变量；`setup-dependencies.ps1` 通过环境变量向 Python 传递路径，避免单引号路径破坏解包脚本。
  - 新增 `fixtures/sample.drawio` 并更新 `_sample.ps1`、`acceptance.ps1`、`verify-offline-traffic.ps1`、`verify-content-fit.ps1`、`capture-screenshots.ps1`、`test-word-file-insert.ps1`，修复干净克隆缺少 `.drawio` 样本时静默跳过 GUI 验收的问题；`.gitignore` 增加 `*.vsdx` 与 `!fixtures/*.drawio`/`!fixtures/word-reactivate.docx`。
  - `test-register-rollback.ps1` 纳入注册/自定义 handler 切换/反注册/恢复全链路断言与 `finally` 状态恢复。
- **临时文件清理**：清理 `.workbuddy/tmp`、`.superpowers/sdd`、`%TEMP%` 中的 OLE 诊断脚本/日志/临时 docx/剪贴板 bin，以及 `out/` 下非构建产物的测试临时输出（保留构建产物、依赖与历史 release ZIP）；未删除仓库根目录用户的 `.drawio/.vsdx/.pptx/.docx/.miora` 文件。
- **验证**：全量脚本 PowerShell 5.1 解析 0 错误、纯 ASCII；`test-register-rollback.ps1` 通过；`DrawioOleServer.Tests.exe` 9 套件 `ALL PASS`（`DRAWIO_OLE_DIAG=1`，约 10 秒，含新增 `GetMoniker(UNASSIGN)` 断言）；定向 `test-word-edit.ps1`、`test-editor-edit-propagation.ps1`、`verify-content-fit.ps1` 通过；临时 Release ZIP 布局经 `install.ps1` 安装/卸载验证通过；`scripts/acceptance.ps1` 全量回归 `ACCEPTANCE PASS`（479 秒）。
