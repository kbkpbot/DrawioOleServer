# 验收记录

## 自动化验收（`scripts/acceptance.ps1`）

2026-12-30 在本机（Windows / Office 16 / WebView2 159 / .NET Framework 4.8）执行，结果 `ACCEPTANCE PASS`：

| 项目 | 结果 |
| --- | --- |
| 依赖准备与构建 | 解包 draw.io webapp v24.2.5；6 个 vendor DLL 版本匹配（`System.Memory 4.0.1.2`、`Unsafe 4.0.4.1`）；`DrawioOleServer.exe` 编译为 x64 winexe |
| 注册校验 | 13 项注册表键值全部通过，含 `InprocHandler32=ole32.dll`、`MiscStatus\1=131089`、`Verb\0/\1` |
| COM 契约 | 7 个 OLE 接口查询、`OleCreate`、`CF_ENHMETAFILE`（4412 字节真矢量 EMF）全部通过 |
| 存储与预览 | `DiagramData` 序列化往返；SVG.NET 预处理 `<foreignObject>` 后输出 4412 字节矢量 EMF，`preview-check.png` 目视确认圆角矩形与文字；PNG 回退 6120 字节 |
| STA/编辑器 | `RunOnSta` STA 线程直接执行无自锁；独立窗口经 `SetVirtualHostNameToFolderMapping` 加载本地 webapp，embed 协议 `init → load → export(svg) → export(png)` 完整跑通 |
| 剪贴板与文件 | `FileDiagramReader` 读 `.drawio` 与 `xmlpng`（`zTXt`/`tEXt` `mxGraphModel`/`mxfile`）；`IPersistFile.Load` 渲染文件自身内容；`CF_EMBEDDEDOBJECT` 返回有效 CFB 复合流；`CF_OBJECTDESCRIPTOR`；`OleSetClipboard`/`OleGetClipboard` 往返通过 |
| 重开与只读存储 | 自定义 XML 模拟编辑后保存至 OLE 流，从只读 `IStorage` 重开后 XML 与 6504 字节真矢量 EMF、WMF 均保留；根存储 CLSID 已写入；`OLEIVERB_SHOW` 不弹编辑窗 |
| 安装 | `scripts/install.ps1` 每用户安装到 `%LOCALAPPDATA%\DrawioOleServer`，随附完整 Apache-2.0 / MS-PL / MIT 许可文本，注册校验通过；卸载清理通过 |
| WPS 演示插入 | 注册 `.drawio` PersistentHandler 后，WPS `KWPP.Application` 直接插入 `.drawio` 得到 `progId=DrawioOle.Document`、`showAsIcon=0`、矢量 EMF 预览；深色块文字自动转白 |
| 首次插入预览保真 | 全部预览由 draw.io 导出官方 SVG（隐藏 `PreviewRenderer` 或编辑器 `save/export`），再转真矢量 EMF/WMF；已彻底删除自绘 `XmlToSvg` 与 `DefaultDiagramSvg` 兜底，导出失败保留原预览；编辑窗口退出时 `ForceRefreshPreview()` 强制重生成。中文粗体清晰度通过 `RegisterLocalizedFonts()` 动态注册本机中英字体别名（如 `Microsoft YaHei→微软雅黑`，本机自动覆盖 28 个双语字体族）解决，与 draw.io 原生 PNG 目视一致且保持矢量 |
| WPS 文件名限制 | WPS 对文件名含多个 `.` 的 `.drawio`（如 `图1.15_模型火车控制系统.drawio`）在「由文件创建」时报「无法创建对象，请确认对象已在系统注册表中注册」，且不启动 COM 服务器；同一文件改名为 `图1-15_模型火车控制系统.drawio`（去掉额外点号）后 WPS 正常插入 `DrawioOle.Document`。PowerPoint 无此问题，属 WPS 自身文件名解析缺陷 |
| 编辑器右上角 X 关闭 | 交由 `DefWindowProc` 正常处理 `WM_CLOSE → DestroyWindow`，在 `WM_DESTROY` 中移除实例并以异步消息释放 WebView2 Controller；禁用 JS 默认对话框防止 `beforeunload` 卡死；PPT 与 WPS 的 `SC_CLOSE` 及真实鼠标点 X 测试均通过 |
| 关闭后再次双击 | 修复四个根因：① 窗口类 `WndProc` 改为静态回调 + `hWnd→实例` 映射（原实现所有窗口共用首个实例，关闭时删错映射项）；② 服务器退出改为基于「最后活动时间」的 30 秒空闲退出（不再依赖容器是否调用 `IOleObject::Close`），处理退出消息前二次校验活动时间戳以消除竞态；③ 每个服务器进程使用独立 WebView2 profile 目录；④ 编辑器窗口为容器拥有的顶层窗口且瞬时置顶。PPT 与 WPS 的「打开→点 X→再双击」测试均通过 |
| 编辑器图标 | 使用 draw.io webapp 自带官方 `favicon.ico` 作为编辑窗口 `hIcon`、`WM_SETICON` 及 `DrawioOleServer.exe` 的 `/win32icon`，标题栏与任务栏均显示 draw.io 橙色图标 |
| 界面语言随系统 | WebView2 环境 `Language` 设为 Windows 系统显示语言（`CultureInfo.InstalledUICulture`），编辑器与隐藏预览 URL 追加 `lang=<映射码>`（`zh-CN→zh`、`zh-TW/HK→zh-tw`、`pt-BR→pt-br`、其余取主语言或回退 `en`），加载随包本地语言资源；本机 zh-CN 目视确认中文菜单与侧栏，离线流量实证仍为零外部内容请求 |
| 编辑器图形修改回流 | 两层验证：① `EditPropagationTests` 在真实 WebView2 draw.io 编辑器中修改标签/样式、新增顶点、删除顶点并触发 embed `save` 动作，确认 OLE XML、真矢量 EMF/WMF 预览更新且 `IOleClientSite.SaveObject`、`IAdviseSink.OnDataChange`（推送刷新后的 `CF_METAFILEPICT`）、`IAdviseSink.OnViewChange` 被调用，关闭重开后编辑内容保留；另验证添加圆形 +「保存退出」(`exit:true`) 路径与 500 ms 延迟关闭；② `test-editor-edit-propagation.ps1` 在 PowerPoint 中真实点击画布、`Ctrl+A`/`Delete`/`Ctrl+S` 并另存 pptx，确认 `ppt/embeddings/oleObject1.bin` 内 XML 与 `ppt/media/image1.emf` 预览同步更新（4412→128 字节）。注意：draw.io embed 模式需显式保存（Ctrl+S / 保存按钮），未保存直接点 X 会丢弃更改 |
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
- 已验证：`build.ps1 -Target All` 编译通过；`DrawioOleServer.Tests.exe all`（6 个套件）在超时保护下 `ALL PASS`；`register.ps1 -Unregister` 按备份恢复 `.drawio` 模拟原关联并还原最终状态。
- 第二轮审核整改（`aff5275` 之后）：WebView2 `WebResourceRequested` 出网白名单 + `index.html` 严格 CSP；WebView2 user-data 目录清理；`build.ps1` 每次同步 `out/webapp`；编辑器创建期 `AddLock` 与同步 `WM_CLOSE`；失败路径 Controller/事件/等待事件清理；`register.ps1` 关联备份刷新；COM 引用、GDI/HGLOBAL 异常释放、跨进程日志 Mutex；`OleStorage` 损坏 ticks 校验、`XmlToSvg` 属性转义与 viewBox 原点保留；新增 Advise/Clone/Draw/离线白名单/损坏数据/转义回归测试。
- 已验证：`build.ps1 -Target All` 编译通过；全套件 `ALL PASS`；`verify-offline.ps1` 通过；`.drawio` 备份刷新与反注册恢复验证通过；`%TEMP%\drawio-ole-server-wv2-*` 由 19 个降至 2 个（其中 1 个为当前存活进程，另 1 个待下次启动重试清理）。
- 2026-12-31 接手复核：修复 `setup-dependencies.ps1` CSP 替换正则未覆盖 `frame-src 'none';` 导致的验收中断；整改后的完整 `scripts/acceptance.ps1` 已执行并通过（`ACCEPTANCE PASS`）。
- 离线实证（`scripts/verify-offline-traffic.ps1`，已纳入全量验收）：通过 `DRAWIO_OLE_DIAG=1` + `DRAWIO_OLE_NETLOG` 启用 Chromium net-log，在 PowerPoint 插入真实文件 → 激活编辑器 → 保存回流的完整周期中采样 WebView2 进程 TCP 连接并解析 net-log。26 条 URL 记录中**非本地内容请求为 0**，服务器日志无 `BLOCKED external request`；仅有 1–3 条 Edge WebView2 运行时自身的后台配置/SmartScreen 连接（`config.edge.skype.com`、`*.smartscreen.microsoft.com`），与嵌入图形内容无关。
- Word 自动化再次复核：Word 16.0 COM 可创建文档，但 `InlineShapes.AddOLEObject` 插入内置 `Excel.Sheet.12` 同样在 60 秒内挂起且无可见对话框，确认属本机 Word 自动化阻塞，需人工在 Word UI 中验证。

## 2026-12-31 全仓代码审核整改

- `OleObject.Load(IStorage)` 同步 `m_contentExtent` 与加载的 extent，避免重开已保存文档时 `Draw` 与 `GetExtent` 不一致；`Close` 加锁读取 `m_dirty` 并区分 `OLECLOSE_SAVEIFDIRTY`/`NOSAVE`。
- `DoVerb` 以 `as IOleInPlaceSite` 安全查询容器窗口；`EnumAdvise`/`EnumDAdvise` 返回 `OLE_E_ADVISENOTSUPPORTED`；`SetAdvise` 支持 `ADVF_ONLYONCE`/`ADVF_PRIMEFIRST` 并拒绝 `ADVF_NODATA`；`DataAdviseHolder` 支持 `ADVF_NODATA`。
- `EmfToWmf` 回放失败时抛异常触发 PNG 回退，不再把空 WMF 交给容器；`SharedEnvironment` 加锁；`DetachResources` 空值防御；`Program.Main` 失败路径释放 OLE；`Log` 处理 `AbandonedMutexException`。
- `OleObject.cs` 按 COM 接口拆为 7 个 partial 文件；Win32 常量统一入 `Native`；删除死代码 `NotifyEditorClosed`；诊断用 JS 错误转发由 `DRAWIO_OLE_DIAG=1` 门控；脚本抽出 `Get-ZipEntryBytes`/`Find-OleEditorWindow`，补充「静态状态与线程归属」文档。
- 验证：7 个测试套件 `ALL PASS`；`scripts/acceptance.ps1` → `ACCEPTANCE PASS`。

## 已知限制与待人工确认

1. **Word UI 路径未在本机自动化验证**：本机 Word 的 `InlineShapes.AddOLEObject` 自动化连内置 `Excel.Sheet.12` 都会挂起，属 Word 自动化/环境阻塞，不是本服务器缺陷。需在 Word 中手动「插入 → 对象 → Draw.io Diagram」验证双击弹窗、内联对象缩放与保存回流。
2. **预览格式**：`CF_ENHMETAFILE` 提供真矢量 EMF；`CF_METAFILEPICT` 由 `EnumEnhMetaFile` + `PlayEnhMetaFileRecord` 将 EMF 的 GDI 记录重放为经典 WMF，供 PowerPoint 保存时刷新缓存图（约 550 字节）。EMF+ 专有注释记录不会进入 WMF，极复杂的渐变/阴影在旧版 WMF 消费者中可能简化。
3. **SVG.NET 特性覆盖**：draw.io 的 `<foreignObject>` 在预处理中移除并改用 `<switch>` 内的原生 `<text>` 回退，复杂富文本（混排、HTML 标签）样式会简化；解析失败时回退 PNG-in-EMF，保证不阻断保存。
4. **无外部软件依赖**：SVG.NET（MS-PL）、ExCSS、System.Memory、Unsafe、WebView2 Core/Loader 均随安装包附带，用户无需安装 Inkscape / Java / LibreOffice。
