# OLE 服务器嵌入 draw.io：需求讨论与可行性验证报告

## 1. 项目目标与已确认需求

`readme.txt` 原始需求：

> 此项目用于实现一个 OLE 服务器，是的 draw.io 绘制的图形，可以嵌入到 word、pptx 等里面，双击即用

经讨论确认的需求边界：

| 条目 | 结论 |
| --- | --- |
| 双击行为 | **就地激活（in-place activation）**：在 Word/PPT 文档原位打开 draw.io 编辑界面，编辑保存后更新文档中的对象 |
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

原型为一次性验证品，放在 `C:\Users\DDT\AppData\Local\Temp\opencode\ole-spike\`，**不属于正式代码**；测试注册表项已清除，`E:\OLE` 仓库未引入原型文件。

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

## 5. 后续设计要点（建议）

1. 以 **方案 A** 立正式设计规格并拆分模块：COM/OLE 宿主、STA 窗口与 WebView2 承载、draw.io 配置与 XML 桥接、预览渲染与 OLE 存储持久化、安装注册。
2. 通过 `PreConfig.js` / `DRAWIO_CONFIG` 关闭云同步与首次存储选择框，定制仅保留本地保存/导出入口。
3. 预览图先用高分辨率 PNG 起步；如需 Word/PPT 无损缩放，再评估 SVG → EMF 转换。
4. 注册方式：安装器写 `HKLM\Software\Classes`（需管理员）或每用户 `HKCU\Software\Classes`（免管理员）；两者都必须包含 `InprocHandler32=ole32.dll`。
5. 分发时随附 `WebView2Loader.dll`、`Microsoft.Web.WebView2.Core.dll` 与解包的 draw.io webapp，并保留 Apache-2.0 许可与署名文件。
