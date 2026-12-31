# draw.io OLE 服务器设计规格

- 日期：2026-12-30
- 状态：已实现（2026-12-31 审核复核并同步实现差异）
- 依据：`docs/OLE-Drawio-可行性验证报告.md`（第 1–8 节的需求讨论、网络调研与两轮可行性验证）

## 1. 目标与非目标

### 1.1 目标

实现一个 Windows 进程外 OLE 本地服务器，使 draw.io 图形能够像 Visio 对象一样嵌入 Word / PowerPoint 文档：

1. 通过「插入 → 对象」或剪贴板粘贴创建嵌入对象，文档内为自包含的 OLE 复合文档，同时保存缓存的 EMF 矢量容器预览。
2. 未安装本服务器的电脑打开文档仍能看到清晰图形（缓存预览）；安装了服务器的电脑双击图形弹出独立的 draw.io 编辑窗口。
3. 编辑保存后，XML 数据与预览图写回文档中的嵌入对象，点击关闭/退出即回到 Word/PPT，文档可独立分发，不依赖外部 `.drawio` 文件。
4. 完全离线：复用本机 draw.io 桌面版解包出的 webapp（Apache-2.0），不访问 `app.diagrams.net` 或任何云服务。

### 1.2 非目标

- 不开发 Word/PPT 的 Office COM 加载项，不向 Office Ribbon 注入自定义选项卡（双击行为定为独立顶层编辑窗口，对齐现代 Office 中 Visio 对象的行为）。
- 不修改 draw.io 编辑器源码，不重新实现绘图引擎。
- 不支持 macOS、Office Web 版、链接对象（linked object，仅支持嵌入对象）。
- 第一阶段不追求 EMF 内为纯矢量图元（见第 6 节分阶段策略）。

## 2. 总体架构

服务器为单个 64 位 Windows 可执行程序（`DrawioOleServer.exe`，`/target:winexe`，.NET Framework 4.8），由 COM 以 `-Embedding` 启动，按 `REGCLS_MULTIPLEUSE` 注册类工厂。

```
┌──────────────────────────── Word / PowerPoint ────────────────────────────┐
│  OOXML: oleObject*.bin (CFB/OLE 复合文档) + media/image*.emf (缓存预览)      │
│  OLE 客户端: IOleClientSite / IAdviseSink / IOleInPlaceSite                │
└───────────────────────────────────▲──────────────────────────────────────┘
                    COM / OLE 调用（落在服务器 MTA RPC 线程）
┌───────────────────────────────────┴──────────────────────────────────────┐
│                        DrawioOleServer.exe (进程外本地服务器)                 │
│  ┌────────────────────┐  ┌────────────────────┐  ┌────────────────────┐  │
│  │ OLE 对象与类工厂    │  │ 存储持久化层        │  │ 预览渲染层          │  │
│  │ IOleObject         │  │ IPersistStorage    │  │ IViewObject2::Draw │  │
│  │ IDataObject        │  │ IPersistFile       │  │ CF_ENHMETAFILE     │  │
│  │ IEnumFORMATETC     │  │ IStorage 流读写    │  │ CF_METAFILEPICT    │  │
│  │ IEnumOLEVERB       │  │ <DiagramXml>       │  │ SVG.NET → EMF/WMF  │  │
│  └─────────┬──────────┘  │ <PreviewPng/Emf>   │  └─────────▲──────────┘  │
│            │             └─────────▲──────────┘            │             │
│            │ DoVerb(PRIMARY/OPEN)  │ 保存回流               │ export 事件  │
│  ┌─────────▼───────────────────────┴───────────────────────┴──────────┐  │
│  │ STA 主线程：消息循环 + 独立顶层编辑器窗口 + WebView2                   │  │
│  │   shim (模拟 parent/opener) ↔ draw.io embed=1&proto=json            │  │
│  │   WebView2 虚拟主机名映射（文件夹直连，无 HTTP 服务/无端口）              │  │
│  └────────────────────────────────────────────────────────────────────┘  │
└──────────────────────────────────────────────────────────────────────────┘
```

**模块边界：**

| 模块 | 职责 | 不负责 |
| --- | --- | --- |
| `OleServer.Program` | STA 启动、`CoRegisterClassObject`、消息泵、STA 任务派发、进程退出条件 | 任何具体 OLE 语义 |
| `OleServer.Com` | COM 接口声明与 v-table 定义（严格按 Windows SDK 顺序） | 业务逻辑 |
| `OleServer.OleObject` | 实现 `IOleObject`、`IDataObject`、`IViewObject2`、`IPersistStorage`、`IPersistFile`、`IEnumFORMATETC`、`IEnumOLEVERB` 及就地接口的最小桩 | 窗口绘制、XML 协议细节 |
| `OleServer.Storage` | OLE 复合文档 `IStorage` 流读写、XML 压缩/解压、版本头 | Office 交互 |
| `OleServer.Preview` | SVG/PNG → EMF/WMF 转换、HIMETRIC 尺寸换算、STGMEDIUM 构造 | 编辑器生命周期 |
| `OleServer.Editor` | 独立顶层窗口、WebView2 生命周期、embed 协议桥接、虚拟主机名映射 | OLE 存储细节 |

## 3. COM 接口与对象模型

### 3.1 CLSID / ProgID / 注册

- CLSID 与 ProgID 在正式实现时固定生成一次，写入安装器与代码常量；文档内对象以 CLSID 为准。
- ProgID：`DrawioOle.Document`（版本无关 ProgID 同值）。
- 注册项（每用户 `HKCU\Software\Classes` 或安装器写 `HKLM\Software\Classes`）：

| 键 / 值 | 内容 | 说明 |
| --- | --- | --- |
| `CLSID\{clsid}` | `Draw.io Diagram` | 插入对象对话框显示名 |
| `CLSID\{clsid}\LocalServer32` | `"<安装路径>\DrawioOleServer.exe"` | COM 自动附加 ` -Embedding` |
| `CLSID\{clsid}\InprocHandler32` | `ole32.dll` | **必需**，缺失时 `OleCreate` 报 `REGDB_E_CLASSNOTREG` |
| `CLSID\{clsid}\ProgID` | `DrawioOle.Document` | ProgID ↔ CLSID 映射 |
| `CLSID\{clsid}\Insertable` | 空字符串 | 出现在「插入 → 对象」列表 |
| `CLSID\{clsid}\DefaultIcon` | `"<安装路径>\DrawioOleServer.exe,0"` | 图标 |
| `CLSID\{clsid}\MiscStatus\1` | `131089` (`0x20011`) | `SETCLIENTSITEFIRST \| CANTLINKINSIDE \| RECOMPOSEONRESIZE`，**不含**就地标志 |
| `CLSID\{clsid}\Verb\0` / `\1` | `&Edit` / `&Open` | 右键菜单动词 |
| `DrawioOle.Document\CLSID` | `{clsid}` | 反向映射 |

### 3.2 接口清单

进程外对象实现以下 `[ComImport, InterfaceIsIUnknown, PreserveSig]` 接口，方法顺序严格与 Windows SDK 一致（含继承链基方法）：

| 接口 | 实现策略 |
| --- | --- |
| `IOleObject`（21 方法） | `SetClientSite` 保存站点；`SetHostNames` 记录容器名；`SetExtent`/`GetExtent` 维护 HIMETRIC 尺寸；`DoVerb` 分派编辑/隐藏；`Advise`/`Unadvise` 保存 `IAdviseSink`；`GetMiscStatus` 返回 `131089`；`GetUserType` 返回「Draw.io 图形」；`EnumVerbs` 返回 `&Edit`/`&Open` 两项；`Close` 关闭编辑窗口；其余返回 `E_NOTIMPL`/`S_OK` |
| `IPersistStorage`（7 方法） | `GetClassID`、`IsDirty`、`InitNew`（写默认图 + 预览）、`Load`（读 `DiagramXml` 并重建预览）、`Save`（写全部流、`Commit`）、`SaveCompleted`、`HandsOffStorage` |
| `IPersistFile`（6 方法） | 支持「由文件创建」与 `OleCreateFromFile` 加载 `.drawio` / `.xml` / 含内嵌 XML 的 `.png`；`GetCurFile`、`IsDirty`、`Load`、`Save`、`SaveCompleted` |
| `IViewObject2`（7 方法） | `Draw` 按 `lprcBounds` 播放当前 EMF；`GetExtent` 返回 HIMETRIC 尺寸；其余返回 `E_NOTIMPL`/`S_OK` |
| `IDataObject`（9 方法） | `EnumFormatEtc` 暴露 `CF_ENHMETAFILE`(`TYMED_ENHMF`)、`CF_METAFILEPICT`(`TYMED_MFPICT`)、`CF_UNICODETEXT`(`TYMED_HGLOBAL`, XML)；`QueryGetData`/`GetData` 返回对应 `STGMEDIUM`；`GetCanonicalFormatEtc` 返回 `S_OK` |
| `IOleInPlaceObject`、`IOleInPlaceActiveObject`、`IOleWindow` | 最小桩：`GetWindow` 在编辑窗口打开时返回其 HWND，`TranslateAccelerator` 返回 `S_FALSE`，激活类方法返回 `S_OK`；不参与就地 UI |
| `IClassFactory` | `CreateInstance` 每次创建独立 `DrawioOleObject` 实例；`LockServer` 维护锁计数 |

`IEnumFORMATETC`、`IEnumOLEVERB` 为轻量辅助 COM 对象。

### 3.3 动词映射

| 动词 | 触发方式 | 行为 |
| --- | --- | --- |
| `OLEIVERB_PRIMARY` (0) / `&Edit` | 双击对象 | 打开独立编辑窗口 |
| `OLEIVERB_OPEN` (-2) / `&Open` | 右键「打开」 | 打开独立编辑窗口（语义同 Primary） |
| `OLEIVERB_SHOW` (-1) | 插入后初次显示 | 不弹窗，仅确保缓存预览有效 |
| `OLEIVERB_HIDE` (-3) | 容器隐藏对象 | 关闭编辑窗口 |
| `OLEIVERB_INPLACEACTIVATE` (-5) / `UIACTIVATE` (-4) | 容器尝试就地激活 | 回退为打开独立编辑窗口，返回 `S_OK` |

## 4. 线程模型与窗口生命周期

1. **进程主线程为 STA**：`CoInitializeEx(COINIT_APARTMENTTHREADED)`，注册隐藏消息-only 窗口与 `WM_APP+1` 任务投递机制，进入 `GetMessage/DispatchMessage` 循环；此后所有窗口创建、WebView2 操作与异步等待都在该 STA 线程完成。
2. **OLE 调用落在 COM 的 MTA RPC 线程**：`DoVerb`、`IPersistStorage::Save`、`IDataObject::GetData` 等由 RPC 线程进入，通过 `RunOnSta(Action)` 封送到 STA 线程；`RunOnSta` 若检测到当前已是 STA 线程则直接执行，避免自锁。同步等待 WebView2 异步 API 时必须使用 `PeekMessage/DispatchMessage` 边等边泵消息。
3. **独立编辑窗口**：
   - 顶层窗口样式 `WS_OVERLAPPEDWINDOW | WS_CLIPCHILDREN | WS_CLIPSIBLINGS`，`WM_PAINT` 用 `BeginPaint/EndPaint` 清空更新区（不使用 `GetDC` 自绘）。
   - 先 `ShowWindow`，再创建 WebView2 Controller 并显式设置 `controller.IsVisible = true`，`WM_SIZE` 同步 `controller.Bounds`。
   - 关闭时 `WM_CLOSE` 交 `DefWindowProc`，在 `WM_DESTROY` 中清理实例映射并 `PostSta` 异步释放 WebView2 Controller；禁止在 `WM_DESTROY` 中同步调用 `IOleClientSite::SaveObject()`（会与 WPS UI 线程死锁）。
   - 进程退出条件：单一 5 秒周期定时器轮询 `ShouldQuitNow()`（锁计数为 0、编辑窗口数为 0、最后活动时间距今满 30 秒）；OLE 入口仅刷新活动时间戳，不取消定时器，退出前在 `WM_RUN_ON_STA(-1)` 处理处二次校验以消除竞态；随后 `CoRevokeClassObject` 并 `PostQuitMessage`，避免留下孤儿服务器进程。
4. **WebView2 依赖**：随安装附带 `WebView2Loader.dll`（匹配 Office 位数）与 `Microsoft.Web.WebView2.Core.dll`；运行时使用系统已安装的 WebView2 Evergreen Runtime，缺失时给出明确错误提示。
5. **无需 HTTP 服务**：通过 WebView2 的 `CoreWebView2.SetVirtualHostNameToFolderMapping("drawio.ole.local", <webapp 目录>, CoreWebView2HostResourceAccessKind.Allow)` 将虚拟主机名直接映射到解包的 draw.io webapp 文件夹，导航到 `http://drawio.ole.local/index.html?embed=1&proto=json&spin=1&ui=atlas&saveAndExit=1`。这样既有标准 HTTP 源语义（避免 `file://` 下的 "Error loading page"），又不开启任何 TCP 监听端口、不引入防火墙或端口冲突问题；该方案已在第二轮验证中实测跑通完整协议与导出。若未来需要动态生成响应，可改用 WebView2 的 `WebResourceRequested` 在进程内拦截供文件，同样不需要 HTTP 服务。

## 5. 数据模型与持久化

### 5.1 OLE 复合文档（CFB）流布局

| 流名 | 内容 |
| --- | --- |
| 根存储 CLSID | 通过 `WriteClassStg` 写入本服务器 CLSID |
| `\2OlePres000` | 遵循 `[MS-OLEDS]` 的 `OLEPresentationStream`，由 Office 依据 `IDataObject`/`IViewObject2` 生成；OOXML 中对应 `media/image*.emf` |
| `DiagramXml` | draw.io 图的 UTF-8 XML（`<mxfile>` 或 `<mxGraphModel>`），无自定义头；带 `DIOLE001` 版本头、压缩标志与全部字段的二进制封装写在 `Meta` 流（支持未压缩与 Deflate） |
| `PreviewPng` | 最近一次编辑器导出的 PNG（用于快速重建预览与 `xmlpng` 兼容） |
| `PreviewEmf` | 最近一次生成的 EMF 缓存（供 `IViewObject2::Draw` 与 `CF_ENHMETAFILE` 使用） |
| `Meta` | 自定义属性：创建/修改时间、编辑器版本、图尺寸（HIMETRIC）、页面索引 |

**为什么同时存 XML 与 PNG**：XML 保证可编辑且与 draw.io 生态兼容；PNG 使无 OLE 宿主也能通过 `PreviewPng` / `xmlpng` 方式提取图形，并作为预览生成输入。

### 5.2 尺寸与坐标

- `IOleObject::SetExtent` / `IViewObject2::GetExtent` 使用 HIMETRIC（1/100 mm）。默认 `10000 × 6000`（10 cm × 6 cm）。
- 预览 EMF 的参考矩形按 96 DPI 与 HIMETRIC 换算：`px = himetric * 96 / 2540`。
- `IViewObject2::Draw` 将 EMF 按 `lprcBounds` 拉伸播放；`CF_METAFILEPICT` 中 `mm = MM_ANISOTROPIC`，`xExt/yExt` 按 0.01 mm 填写。

### 5.3 `IPersistFile` 格式支持

- `.drawio` / `.xml`：直接解析 `<mxfile>` / `<mxGraphModel>`。
- `.png`：若含 draw.io 的 tEXt 块 `drawio`（`xmlpng`），读取压缩 XML 作为图源；否则拒绝并返回明确错误。
- 保存为文件时输出标准 `.drawio` XML。

## 6. 预览渲染与格式转换

通过 `IPreviewConverter` 接口抽象，默认采用**进程内 SVG.NET 真矢量 EMF**，并保留 PNG-in-EMF 作为回退。用户无需安装 Inkscape、Java 或 LibreOffice 等外部软件。

### 6.1 主路径：SVG.NET → 真矢量 EMF/WMF

- 编辑器导出 `{action:'export', format:'svg'}`；SVG 输出自带 `<switch><foreignObject>…<text>…</switch>` 结构。
- **SVG 预处理（必需）**：
  1. 移除所有 `<foreignObject>` 节点，使 `<switch>` 中的原生 `<text>` 回退分支成为首选；同时移除末尾的 `Text is not SVG - cannot display` 提示 `<switch>`。此步骤也可在编辑器侧设置 `mxClient.NO_FO = true` 辅助，但以 XML 预处理为准。
  2. 从 `viewBox` 读取宽高，显式设置 `SvgDocument.Width` / `Height`（像素）与 `ViewBox`，避免 SVG.NET 的百分比默认值导致 `ScaleTransform` 无效。
- 使用 **SVG.NET 3.4.8**（MS-PL 许可）在进程内绘制到 `System.Drawing.Imaging.Metafile`（`EmfType.EmfOnly`，显式矩形边界），`doc.Draw(g, new SizeF(w, h))` 记录 GDI+ 矢量指令；`GetEnhMetaFileBits` 得到 EMF 字节。
- `CF_METAFILEPICT` 由同一 SVG 渲染器录制到 `CreateMetaFile` 的 WMF DC，或通过 EMF 播放转换；PowerPoint 刷新 `media/image*.emf` 使用此格式。
- **随包依赖**（均为 DLL，无需用户另装软件）：`Svg.dll`、`ExCSS.dll`（4.2.3）、`System.Memory.dll`（4.0.1.2）、`System.Runtime.CompilerServices.Unsafe.dll`（4.0.4.1）、`System.Numerics.Vectors.dll`（4.1.4.0）。缺少 `System.Numerics.Vectors` 或 `Unsafe`/`Memory` 时 `SvgUnitConverter` 会静默失败、所有几何属性变为 0 并渲染空白，安装器与启动自检 `PreviewSelfCheck` 必须确保这五个 DLL 同目录存在。
- **已验证**：真实 draw.io SVG 经预处理后生成 4412 字节 EMF，回渲检查圆角矩形与 "Hello draw.io OLE" 文字均正确。

### 6.2 回退路径：PNG-in-EMF

当 SVG 解析或矢量转换失败（如含不支持的 SVG 特性）时，回退到 `{action:'export', format:'png', scale:2}`：

- 生成 EMF：`CreateEnhMetaFile` + GDI+ 将 PNG 绘制到 EMF DC（EMF 容器内嵌位图）。
- 生成 `CF_METAFILEPICT`：`CreateMetaFile` + `CreateDIBSection` + `StretchDIBits`，装入 `HGLOBAL` 的 `METAFILEPICT` 结构。
- 保证任何图形都能产出有效预览，不因转换器限制而阻断保存。

`IDataObject::GetData` 每次调用都新建 `HENHMETAFILE` 或 `HGLOBAL`（`pUnkForRelease = null`，由调用方释放），不复用跨调用 GDI 句柄。

## 7. 编辑与保存回流

### 7.1 embed 协议桥接

因 WebView2 顶层窗口没有真实 iframe 父窗口，在 `AddScriptToExecuteOnDocumentCreatedAsync` 注入 shim：

- 定义 `window.parent` / `window.opener` 为带 `postMessage` 的代理对象，将编辑器发来的消息转发到 `window.chrome.webview.postMessage`。
- 包装 `window.addEventListener('message', ...)`：宿主发往编辑器的 `action` 消息将其 `event.source` 校正为代理对象，满足 draw.io 的 `L.source == (window.opener || window.parent)` 校验。
- 宿主通过 `ExecuteScriptAsync("window.__oleHostSend(<json>)")` 发送 `action` 消息。

### 7.2 事件流

```
DoVerb(PRIMARY/OPEN) → 打开窗口并导航 → {event:'init'}
  → 宿主 {action:'load', xml, autosave:0, title}
  → {event:'load', bounds, scale, xml}
  → 用户编辑 → 点击 Save / Save & Exit → {event:'save', xml, exit?}
      → 更新内存 XML、标记 dirty
      → {action:'export', format:'png', scale:2} → {event:'export', data}
      → 更新 PreviewPng / PreviewEmf / WMF
      → IAdviseSink::OnViewChange(DVASPECT_CONTENT, -1) + IOleClientSite::SaveObject()
      → 若 exit=true 关闭窗口
  → 点击 Exit → {event:'exit', modified} → 若 modified 提示保存或按容器策略取消
```

- `autosave` 关闭，避免与 Office 保存竞态（参考 OfficeDrawIo 已知的自动保存导致 PPT 图片消失问题）。
- `IStorage` 实际写入发生在 Office 调用 `IPersistStorage::Save` 时，写入 `DiagramXml`、`PreviewPng`、`PreviewEmf`、`Meta` 并执行 `Commit(STGC_DEFAULT)`。
- 编辑器关闭不销毁 `DrawioOleObject`，仅关闭窗口与 Controller；对象仍留在容器内直至 `Close`。

### 7.3 剪贴板粘贴

`GetClipboardData` / `IDataObject` 提供：
- `CF_ENHMETAFILE` / `CF_METAFILEPICT`：预览图；
- `CF_EMBEDDEDOBJECT`（注册剪贴板格式）：OLE 复合文档字节流，用 `OleSetClipboard` 提供 `IDataObject`，使从配套小工具复制到 Word/PPT 时生成真正的嵌入对象；
- `CF_OBJECTDESCRIPTOR`：对象 CLSID、尺寸与友好名。

## 8. 安装、安全与分发

- 安装目录包含：`DrawioOleServer.exe`、解包的 `webapp/`（约 72 MB，来自 draw.io Desktop v24.2.5 Apache-2.0）、`WebView2Loader.dll`、`Microsoft.Web.WebView2.Core.dll`、预览转换依赖（`Svg.dll` MS-PL、`ExCSS.dll`、`System.Memory.dll`、`System.Runtime.CompilerServices.Unsafe.dll`、`System.Numerics.Vectors.dll`）、`NOTICE` 与 `LICENSE-Apache-2.0.txt` / `LICENSE-MS-PL.txt` / `LICENSE-MIT.txt`。`setup-dependencies.ps1` 对 5 个 NuGet DLL 做固定 SHA256 校验。
- 注册：安装器写 `HKLM\Software\Classes`；若以普通用户运行，可回退到 `HKCU\Software\Classes`（COM 同样识别）。`register.ps1` 首次注册前备份 `.drawio` 原关联，卸载时按 CLSID 与 ProgID 精确清理并恢复原关联，不删除用户既有文件类型键。
- 位数：默认 x64；若目标环境存在 32 位 Office，另编译 x86 版本并按 Office 位数安装（进程外 COM 跨位数可通信，但本地服务器与加载的 WebView2Loader 位数需一致）。
- 虚拟主机名映射只暴露安装目录内的 `webapp` 静态文件，无网络监听端口；编辑器 URL 由本地构造，不接受外部输入。
- 编辑器不向任何外部域名发起请求，采用三层硬约束：① `setup-dependencies.ps1` 每次解包后把 `PreConfig.js` 的 `EXPORT_URL`、`PLANT_URL` 置 `null`（`sync=manual`），并把 `index.html` 的 CSP 收紧为 `connect-src 'self'; img-src 'self' data:; ...`，消除原版对 draw.io / diagrams.net / Google Fonts 与 `img-src *` 的放行；② 编辑窗口与隐藏渲染的 WebView2 均通过 `OfflineWebView.Configure()` 注册 `WebResourceRequested` 白名单，仅允许 `drawio.ole.local` / `data:` / `blob:` / `about:` / `edge://`，其余请求返回 403；③ `scripts/verify-offline.ps1` 校验 PreConfig、CSP、拦截代码与许可文件并纳入全量验收。`embed=1` 模式本身隐藏云存储入口与首次存储选择框。

## 9. 错误处理与边界

| 场景 | 处理 |
| --- | --- |
| WebView2 运行时缺失 | 记日志提示安装 Evergreen Runtime，不弹阻塞式 MessageBox；`DoVerb` 返回 `E_FAIL`，不影响已保存文档的预览显示 |
| 图 XML 损坏 | `IPersistFile::Load` 返回 `E_FAIL` 并记日志；`IPersistStorage::Load` 在 `Meta` 流损坏时回退到 `DiagramXml`，仍无效则用默认图重建预览，避免文档无法打开 |
| 超大图（> 10 MB XML） | 以 Deflate 压缩存储；导出 PNG 限制 scale 与像素上限 |
| 多个对象同时打开编辑窗口 | 每个 `DrawioOleObject` 实例独立窗口与 XML 状态，互不干扰 |
| Office 异常退出 | 服务器在最后一个对象释放且编辑窗口关闭后自行退出；不留下孤儿进程 |
| `IAdviseSink::OnViewChange` 失败 | 记日志但不中断保存流程，仍完成 `IPersistStorage::Save` |

## 10. 测试策略

1. **单元测试**：XML 压缩/解压、流布局读写、`xmlpng` 解析、HIMETRIC 换算、EMF/WMF 生成有效性（检查 EMF 头与 PlayEnhMetaFile 返回值）。
2. **COM 契约测试**：`CoCreateInstance` 查询全部接口、`EnumFormatEtc`、`EnumVerbs`、`OleCreate` 与 `IPersistStorage`/`IPersistFile` 往返。
3. **PowerPoint 集成测试（自动化）**：插入对象 → 校验 `oleObject*.bin` 与 `media/image*.emf` → `DoVerb(PRIMARY)` → 独立窗口出现 → 触发 `save/export` → 保存 pptx → 校验 `media/image*.emf` 字节更新且与导出 SVG/PNG 对应 → 重新打开校验 XML 与预览。
4. **Word 集成测试**：因本机 Word 自动化 `AddOLEObject` 存在环境阻塞，采用 UI「插入 → 对象」与剪贴板粘贴验证；重点检查内联对象显示、双击弹窗、保存回流与版式缩放。
5. **无服务器查看验证**：卸载注册后打开已保存的 docx/pptx，确认 EMF 预览正常显示且无「对象无法激活」错误。
6. **离线与合规验证**：`scripts/verify-offline.ps1` 校验 `PreConfig.js` 外链占位符已置 null、严格 CSP、WebView2 拦截代码、`sync=manual` 与许可文件齐全；建议人工抓包确认无外部网络请求。

## 11. 实施阶段与未决项

| 阶段 | 交付 | 验证方式 |
| --- | --- | --- |
| P1 COM 与存储 | 类工厂、注册、`IOleObject`/`IPersistStorage`/`IDataObject`/`IViewObject2`、CFB 流读写 | COM 契约测试 + PPT 插入/保存/重开 |
| P2 编辑器窗口与协议 | STA 窗口、WebView2、虚拟主机名映射、embed shim、save/export 回流 | PPT 双击弹窗 + 预览更新 |
| P3 预览与剪贴板 | SVG.NET 真矢量 EMF/WMF + PNG 回退、`CF_METAFILEPICT`、`IPersistFile`、`CF_EMBEDDEDOBJECT` | PPT/Word 粘贴与预览刷新测试 |
| P4 安装与打磨 | 安装器、配置注入、错误处理、署名、Word UI 验证 | 干净环境部署测试 |

**范围裁剪与后续增强：**
1. 第一阶段发布即支持「SVG.NET 进程内真矢量 EMF/WMF」主路径，并以 PNG-in-EMF 作为兼容性回退；用户无需安装 Inkscape / Java / LibreOffice 等外部软件。注：draw.io Docker 镜像中的 EMF 转换用于 EMF → SVG（VSDX 导入），不用于本方向。
2. 第一阶段仅交付 x64 服务器；32 位 Office 支持通过同一代码库增编 x86 版本实现，列为后续增强。
3. 第一阶段通过 Word/PPT「插入 → 对象」与 `IPersistFile`（由文件创建 `.drawio`）创建对象；`CF_EMBEDDEDOBJECT` 剪贴板粘贴与配套的「复制为 OLE 对象」小工具安排在 P3/P4，不作为 MVP 必需。
