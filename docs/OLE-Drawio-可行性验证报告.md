# OLE 服务器嵌入 draw.io：需求讨论与可行性验证报告

> 本文为立项初期的可行性讨论与阶段性验证记录，保留当时的判断与待办原貌。最终实现、架构与验收结果请以 `docs/HANDOVER.md`、`docs/AGENT-HANDOVER.md`、`docs/acceptance-notes.md` 为准：Word 插入/激活 OLE、真矢量 EMF/WMF 预览、离线编辑器及全套 Office/WPS 验收均已完成并通过。

## 1. 项目目标与已确认需求

`readme.txt` 原始需求：

> 此项目用于实现一个 OLE 服务器，是的 draw.io 绘制的图形，可以嵌入到 word、pptx 等里面，双击即用

经讨论确认的需求边界：

| 条目 | 结论 |
| --- | --- |
| 双击行为 | **弹出独立编辑窗口**（见第 7 节）：对齐现代 Office 中嵌入 Visio 对象的体验；纯 OLE 服务器实现，不开发 Office 加载项，编辑保存后更新文档中的对象 |
| 技术栈 | 尚未最终拍板；先比较方案取舍与可行性 |
| draw.io 来源 | 优先复用**本机已安装的 draw.io 桌面版**，完全离线、版本可控 |
| 成功标准（推断，待正式设计确认） | 插入 → 显示 → 双击编辑 → 保存回流整条链路跑通；文档可独立分发，不依赖外部 `.drawio` 文件 |

## 2. 本机环境勘查

- **draw.io 桌面版**：`C:\Program Files\draw.io\draw.io.exe`（Electron 应用，`resources\app.asar` 约 98 MB；包版本 24.2.5，更新器标记 24.14.0；许可证 Apache-2.0）。
- **可直接复用的 webapp**：`app.asar` 内 `drawio/src/main/webapp/` 含完整的 `index.html`、`js/app.min.js`（约 8 MB）、`js/export.js`、`mxgraph/mxClient.js`、模板、图标、样式及 `js/PreConfig.js` / `PostConfig.js` 配置钩子。解包后约 72 MB，**无需联网、无需重写编辑器**，许可证允许随产品分发（保留署名与许可文本）。
- **Office**：Office 16（Word / PowerPoint 均已安装，`Word.Application.16`、`PowerPoint.Application.16`）。
- **WebView2**：运行时 `159.0.4402.78`；VS 2022 自带 `Microsoft.Web.WebView2.Core.dll` 1.0.2903.40 与 `WebView2Loader.dll`。
- **编译工具链**：Visual Studio 2022 Community、Roslyn `csc.exe`、Windows SDK 10.0.26100、.NET Framework 4.8 运行时（4.7.2 引用程序集）。

## 3. 方案对比

| 方案 | 做法 | 优点 | 代价 |
| --- | --- | --- | --- |
| **A. C#/.NET COM 本地服务器 + WebView2**（推荐） | 进程外 OLE 服务器实现 `IOleObject`、`IOleInPlaceObject`、`IOleInPlaceActiveObject`、`IPersistStorage`、`IDataObject`、`IViewObject2`；在 Office 提供的 HWND 中嵌入 WebView2 加载本地 draw.io，XML 经消息桥双向同步 | 开发效率高；WebView2 随 Win10/11 普及；完全离线；进程隔离，不拖垮 Office | .NET COM 互操作、STA 线程、加速键路由、DC 绘制与 DPI 需仔细处理 |
| **B. C++ ATL + WebView2** | 原生 ATL 实现 OLE 接口 | 就地激活行为最可控、最贴近原生 OLE 服务器 | 开发量与维护成本高 |
| **C. 复用已安装的 draw.io.exe** | OLE 壳把桌面版顶层窗口 reparent 到 Office 就地框架，靠文件/CLI 交换图形 | 不碰 webapp | Electron 顶层窗口跨进程重挂在焦点、缩放、Z 序、DPI 上极脆弱，且绑定特定安装路径与版本，不适合分发 |

## 4. 可行性验证（Spike）结果：通过

验证目标：C# 进程外 COM/OLE 本地服务器能否被真实 PowerPoint 插入、双击就地激活，并在 Office 文档窗口内用 WebView2 加载本地 draw.io。

原型为一次性验证品，放在 `%TEMP%\ole-spike\`，**不属于正式代码**；测试注册表项已清除，正式仓库未引入原型文件。

### 4.1 已验证通过的链路

1. **COM 注册与激活**：`LocalServer32` + `ProgID` + `Insertable` + `InprocHandler32=ole32.dll` 注册后，COM 以 `-Embedding` 启动 64 位本地服务器并完成 `IClassFactory::CreateInstance`；`IOleObject`、`IPersistStorage`、`IViewObject2`、`IDataObject`、`IOleInPlaceObject`、`IOleInPlaceActiveObject` 接口查询全部通过。
2. **PowerPoint 插入与保存**：`Shapes.AddOLEObject` 成功创建嵌入对象；PowerPoint 依次调用 `SetClientSite → IPersistStorage.InitNew → Advise → SetHostNames → SetExtent → DoVerb(OLEIVERB_HIDE) → IDataObject.QueryGetData/GetData(CF_ENHMETAFILE/CF_METAFILEPICT)`，并成功保存 `.pptx`。
3. **双击就地激活**：重新加载文档后 `DoVerb(OLEIVERB_PRIMARY)` 触发 `CanInPlaceActivate → OnInPlaceActivate → GetWindowContext → OnUIActivate → IOleInPlaceFrame/IOleInPlaceUIWindow.SetActiveObject`，创建子 HWND，返回 `ACTIVATION COMPLETE`。
4. **WebView2 承载 draw.io**：在子 HWND 上创建 WebView2 Controller，加载本地 draw.io webapp（通过 `http://127.0.0.1:8765/index.html`），截图确认 draw.io 编辑器在幻灯片原位完整渲染（出现首次启动的 "Save diagrams to" 存储选择框，正式实现需通过配置关闭）。

### 4.2 验证中踩到并解决的 5 个关键坑

1. **必须注册 `InprocHandler32 = ole32.dll`**：缺失时 `OleCreate` 与 Office 插入报 `REGDB_E_CLASSNOTREG`，而 `CoCreateInstance` 却能成功，极具迷惑性。
2. **STA 线程亲和性**：OLE 调用落在 COM 的 MTA RPC 线程，WebView2 与子 HWND 必须在独立 STA 线程创建并跑消息循环；同步等待 WebView2 异步初始化时要边等边 `PeekMessage/DispatchMessage`，否则死锁。
3. **禁止在 `DoVerb` 期间对子 HWND 调用 `GetDC` 自绘**：会与 Office UI 线程产生跨进程 `SendMessage` 死锁（Office 正等待 `Activate` 返回）；绘制交给 WebView2。
4. **COM 服务器必须编译为 `/target:winexe`**：控制台子系统会在 COM 以 `-Embedding` 启动时弹出黑色控制台窗口。
5. **draw.io 需经本地 HTTP 提供**：`file://` 加载会报 "Error loading page. Please try refreshing."；改用回环 HTTP 服务后正常。

### 4.3 未验证事项

- **Word 插入路径**：本机 Word 的 `InlineShapes.AddOLEObject` 自动化连内置 `Excel.Sheet.12` 都会挂起，属 Word 自动化/环境问题，不能据此判定服务器与 Word 不兼容；正式阶段需通过 Word UI「插入 → 对象」或从文件插入 `.bin` 再验证。
- **数据闭环**：OLE 复合文档中的 `DiagramXml` 与预览图流、`IDataObject` 的有效 `CF_ENHMETAFILE`/`CF_METAFILEPICT`、`IPersistStorage::Save` 与 `IAdviseSink::OnViewChange`、WebView2 ↔ draw.io 的 XML 双向桥接与脏标记，均留待正式设计。
- **交互细节**：键盘/加速键路由（`TranslateAccelerator`）、焦点切换、`SetObjectRects` 缩放、DPI 适配。

## 5. 网络方案调研与借鉴

### 5.1 draw.io 官方 embed 模式（协议层直接复用）

- 资料：[jgraph/drawio-integration](https://github.com/jgraph/drawio-integration)、[Embed mode 参考](https://www.drawio.com/docs/reference/embed-mode)、[Embedding 示例](https://www.drawio.com/docs/tutorials/embedding-walkthrough)。
- 机制：宿主以 `?embed=1&proto=json`（可选 `configure=1`）加载编辑器，通过 `postMessage` 交换 JSON：
  - 编辑器 → 宿主 `{event:'init'}`，宿主回 `{action:'load', xml:'...'}`；
  - 用户保存 → `{event:'save', xml:'...'}`（`autosave:1` 时另有 `{event:'autosave'}`），退出 → `{event:'exit', modified}`；
  - 宿主可发 `{action:'export', format:'xmlpng'|'png'|'svg'}`，一次拿回**预览图 + 内嵌 XML**。
- **本地可行性线索**：从本机 `app.asar` 解包出的 `js/app.min.js` 中已检索到 `embed=1`、`proto=json`、`xmlpng`、`event:"init"`、`saveAndExit` 等标识，说明离线 webapp 自带该协议，WebView2 桥接不必魔改 draw.io 或依赖其内部 API。官方注明 embed 模式「仅在 `embed.diagrams.net` 上受支持」，因此**从本地回环 HTTP 服务跑通完整 `init → load → save/export` 流程**应作为下一轮小验证。
- `configure=1` / `configure` 事件可用于注入配置，关闭实测出现的首次 "Save diagrams to" 存储选择框与云同步入口。

### 5.2 draw.io 原生「XML 嵌在 PNG 中」（`xmlpng`）

- 资料：[XML in PNG](https://drawio.com/docs/manual/export/xml-in-png/)。
- draw.io 导出的 PNG 可在 tEXt 块（键名 `drawio`）中携带压缩后的图 XML，一张 PNG 同时是可见预览与可编辑源文件。
- **借鉴**：OLE 复合文档除独立的 `DiagramXml` 流外，预览图可直接采用 `xmlpng` 产物；在没有安装我们 OLE 服务器的机器上，Office 仍能显示正确图形（降级为静态图），安装后可就地编辑，兼顾独立分发与可编辑性。

### 5.3 `samartzidis/OfficeDrawIo`（最接近的开源实现，Apache-2.0）

- 仓库：https://github.com/samartzidis/OfficeDrawIo
- 路线是 **COM 加载项 + 图片**，而非 OLE：
  - 将 draw.io 可编辑 PNG 以 basE91 编码、加前缀 `office-drawio:`，存入 Word/PPT 图片形状的 `Title`（替代文本）；
  - Word 通过 `Application.WindowBeforeDoubleClick` 捕获双击；PPT 无对应事件，使用全局鼠标钩子 `Gma.System.MouseKeyHook`；
  - 双击时解码 PNG 到临时目录，启动 `draw.io.exe <file.png>`，用 `FileSystemWatcher` 监听保存后删除旧形状、按原位与旋转重新插入新图。
- **可借鉴**：文档内嵌负载的简化思路、PPT 双击劫持方式（OLE 路线不需要）、外部编辑器变更监听。
- **其痛点正是本方案优势**：必须安装加载项才能编辑（他人只能看图）；README 明确指出杀软/Defender 常拦截 Office 启动 `draw.io.exe`（`Access is denied`），需添加排除项；draw.io 自动保存会导致 PPT 图片偶发消失；basE91 使负载膨胀且 v1/v2 格式不兼容。

### 5.4 官方 Office 加载项与其他参考

- [draw.io 官方 Office 加载项](https://www.drawio.com/docs/integrations/microsoft/microsoft-office-diagrams/)（AppSource `WA200000113`）：插入渲染图片，通过功能区 `Edit Selected` 打开外部编辑器、`Update Selected/Update All` 手动刷新，**不是就地激活**。可见真正的 OLE 就地编辑是本项目差异化所在。
- [Microsoft Learn：Implementing In-Place Activation](https://learn.microsoft.com/en-us/windows/win32/com/implementing-in-place-activation)：确认本地服务器（EXE）就地激活时，就地窗口属于服务器进程、父窗口属于容器进程，输入由服务器消息循环分发——与 Spike 结论一致；另可关注 `IOleInPlaceSiteEx::OnInPlaceActivateEx` 减少激活重绘，以及复合菜单合并（`InsertMenus`/`SetMenu`）行为。
- 矢量预览：[SVG → Word 取消组合 → PPT](https://qiita.com/Ping/items/aeaa378fedb7d6a5cf95) 步骤繁琐且渐变等效果会丢失；[jgraph/drawio Docker 镜像](https://github.com/fjudith/docker-draw.io) 带 EMF 转换支持（用于 VSDX 导出），后续若要 Office 原生矢量预览可调研复用，而非自研 SVG → EMF。

## 6. 后续设计要点（建议）

1. 以 **方案 A** 立正式设计规格并拆分模块：COM/OLE 宿主、STA 窗口与 WebView2 承载、draw.io 配置与 XML 桥接、预览渲染与 OLE 存储持久化、安装注册。
2. XML 桥接优先采用官方 `embed=1&proto=json` 的 `postMessage` 协议（先验证本地 HTTP 承载能否完整跑通 `init → load → save/export`）；通过配置关闭云同步与首次存储选择框。
3. 预览图先用高分辨率 PNG（优先 `xmlpng`，XML 与图像同源）；如需 Word/PPT 无损缩放，再评估复用 draw.io 的 SVG → EMF 转换能力。
4. 注册方式：安装器写 `HKLM\Software\Classes`（需管理员）或每用户 `HKCU\Software\Classes`（免管理员）；两者都必须包含 `InprocHandler32=ole32.dll`。
5. 分发时随附 `WebView2Loader.dll`、`Microsoft.Web.WebView2.Core.dll` 与解包的 draw.io webapp，并保留 Apache-2.0 许可与署名文件。

## 7. 体验目标收敛：Visio 式独立编辑窗口

用户明确目标：**使用体验与在 Word/PPT 中嵌入 Visio 对象一样**。据此收敛如下：

- **双击形态选择**：弹出服务器进程的独立顶层编辑窗口（带完整 draw.io 工具栏），而非在文档内嵌画布 + 合并 Office Ribbon。这与微软[当前支持文档](https://support.microsoft.com/en-us/office/copy-a-visio-drawing-to-word-powerpoint-or-excel-e301fef0-27cf-4540-9f91-901a824074ee)描述的现代 Office 嵌入 Visio 行为一致；在 Ribbon 时代，OLE 接口本身无法注入自定义选项卡，若要做 Ribbon 融合必须额外开发 Office COM 加载项，本项目不采用。
- **部署形态**：纯 OLE 本地服务器，无需 Word/PPT 加载项；查看者即使未安装本软件，仍可依靠文档内缓存的矢量预览正常看图。

### 7.1 与第 4 节 Spike 相比的设计调整

| 方面 | 第 4 节 Spike（就地激活） | 目标形态（独立编辑窗口） |
| --- | --- | --- |
| `DoVerb` | `OLEIVERB_PRIMARY` → 在 Office 父窗口下创建子 HWND | `OLEIVERB_PRIMARY` / `OPEN` / `SHOW` → 打开独立顶层窗口；`HIDE` → 隐藏 |
| 线程与窗口 | 子 HWND + WebView2 必须绑定到 STA 线程，需处理跨进程消息死锁 | 独立顶层窗口 + 自己的 STA 消息循环，不挂在 Office 窗口树下 |
| `GetMiscStatus` | 含 `OLEMISC_INSIDEOUT` / `OLEMISC_ACTIVATEWHENVISIBLE` 等就地标志 | 去掉就地标志，保留 `OLEMISC_SETCLIENTSITEFIRST`、`OLEMISC_CANTLINKINSIDE`、`OLEMISC_RECOMPOSEONRESIZE` |
| 命令与动词 | `EnumVerbs` 返回 `E_NOTIMPL` | 注册 `Verb\0 = &Edit`、`Verb\1 = &Open`，实现 `EnumVerbs` |
| 静态预览 | `IDataObject` 返回 `DV_E_FORMATETC`，`IViewObject2::Draw` 为文字占位 | 必须提供真实 `CF_ENHMETAFILE` / `CF_METAFILEPICT`，并将 `\2OlePres000` 写入 OLE 复合文档（对应 OOXML 中 `media/image*.emf`） |
| 数据持久化 | `IPersistStorage` 空实现 | `IStorage` 中写入 draw.io XML 与 EMF 预览；`IPersistFile` 支持「由文件创建」`.drawio` |
| 保存回流 | 未实现 | 编辑器 `save` 事件 → 更新存储与预览 → `IAdviseSink::OnViewChange` + `IOleClientSite::SaveObject` |
| 剪贴板 | 未实现 | `IDataObject` 支持 `CF_EMBEDDEDOBJECT` / `CF_OBJECTDESCRIPTOR`，对应 Visio → Office 的复制粘贴体验 |

### 7.2 验证结论

第 8 节的第二轮验证已跑通本地离线 embed 协议、EMF 预览写回与保存回流；Word 插入路径与真矢量 EMF 转换仍需在正式设计阶段确认（见 8.3）。

## 8. 第二轮可行性验证（独立窗口 + 官方 embed 协议 + EMF 预览 + 保存回流）：通过

在临时目录 `%TEMP%\ole-spike2\` 另建一次性原型（可丢弃，测试注册表项已清除），验证 Visio 式目标形态的关键链路。

### 8.1 已验证通过的链路

1. **独立编辑窗口**：PowerPoint 插入 `DrawioOle.Document` 后，`DoVerb(OLEIVERB_PRIMARY)` 在服务器进程的 STA 线程创建独立顶层窗口并承载 WebView2；截图确认 draw.io 完整编辑器（含 `Save` / `Save & Exit` / `Exit`、图形已加载）正常显示。
2. **官方 embed 协议离线可用**：通过本地回环 HTTP 承载解包的 webapp，URL 带 `embed=1&proto=json&spin=1&ui=atlas&saveAndExit=1`，完整跑通 `{event:'init'} → {action:'load', xml} → {event:'load'} → {action:'export', format:'png'} → {event:'export', data}`。因 WebView2 顶层窗口没有真实 iframe 父窗口，需注入轻量 shim 模拟 `window.parent` / `window.opener` 并校正 `MessageEvent.source`，宿主与编辑器用 `postMessage` 桥接。
3. **Visio 式预览与保存回流**：`EnumFormatEtc` / `IDataObject` 同时提供 `CF_ENHMETAFILE`（`TYMED_ENHMF`）与 `CF_METAFILEPICT`（`TYMED_MFPICT`），`IViewObject2::Draw` 播放 EMF。编辑器导出 PNG 后生成 EMF/WMF 预览并调用 `IAdviseSink::OnViewChange` + `IOleClientSite::SaveObject`；PowerPoint 重新请求 `CF_METAFILEPICT`，保存的 `.pptx` 中出现 `ppt/media/image1.emf`（51652 字节，与更新后的 EMF 一致）与 `ppt/embeddings/oleObject1.bin`。这正是 Visio 对象「文档内含可编辑 OLE 本体 + EMF 缓存预览、无软件也能看图」的结构。
4. **注册项**：`LocalServer32`、`InprocHandler32=ole32.dll`、`Insertable`、`ProgID`、`DefaultIcon`、`Verb\0=&Edit`、`Verb\1=&Open`、不含就地标志的 `MiscStatus\1=131089`。

### 8.2 本轮新增的 5 个工程要点

1. **WebView2 顶层窗口必须设置 `controller.IsVisible = true`**：在窗口 `ShowWindow` 之前创建 Controller 时，其 `Chrome_WidgetWin_0` 子窗口默认隐藏；另需为顶层窗口设置 `WS_CLIPCHILDREN | WS_CLIPSIBLINGS`，并在 `WM_PAINT` 中正确调用 `BeginPaint/EndPaint`。
2. **`RunOnSta` 必须识别当前已在 STA 线程**：`WebMessageReceived` 回调本身就运行在 STA 线程上，若再向 STA 泵投消息并阻塞等待会自锁。
3. **PowerPoint 刷新 `media/*.emf` 用的是 `CF_METAFILEPICT`（cf=3, `TYMED_MFPICT`=32）**：仅提供 `CF_ENHMETAFILE` 只能满足插入时的部分查询，保存时仍会沿用旧预览。
4. **embed 协议需要 shim 桥接**：draw.io 以 `window.opener || window.parent` 作为 `postMessage` 目标并校验 `event.source`；在 WebView2 顶层窗口中需模拟该对象并让宿主消息的 `source` 与之相等。
5. **OLE 调用仍在 MTA RPC 线程**：窗口创建、`IAdviseSink::OnViewChange`、`SaveObject` 等跨线程调用需注意封送与重入。

### 8.3 剩余风险

- **真矢量 EMF**：本轮 EMF/WMF 由 draw.io 导出的 PNG 封装而成（EMF 容器内为位图），可保证预览随编辑刷新且 Office 正常显示，但并非矢量；若要与 Visio 的矢量清晰度完全一致，需引入 SVG → EMF 矢量转换（可调研复用 draw.io Docker 镜像的 EMF 转换能力）。
- **Word 插入与对象持久化**：`IPersistStorage::Save` 目前只记录调用，尚未把 draw.io XML 实际写入 `IStorage` 流（例如 `DiagramXml`）。正式实现需落地流读写、`IPersistFile`、`EnumVerbs` 与剪贴板 `CF_EMBEDDEDOBJECT`，并在 Word UI「插入 → 对象」路径上验证（本机 Word 自动化 `AddOLEObject` 连内置 Excel 对象都挂起，属自动化环境问题）。
