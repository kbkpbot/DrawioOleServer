# DrawioOleServer — 面向 Office / WPS 的 draw.io OLE 服务器

[English](README.md) | [简体中文](README.zh-CN.md)

一个 Windows 进程外 OLE 本地服务器，让 draw.io 图形像 Visio 对象一样嵌入 Word、PowerPoint 和 WPS：未激活时显示缓存的**真矢量 EMF/WMF 预览**，双击弹出**独立、完全离线的 draw.io 编辑器**，保存后把 XML 与刷新后的预览回流到 OLE 复合文档。

## 效果演示

**PowerPoint 中嵌入的矢量预览** — 任意缩放均清晰，无需外部看图工具：

![PowerPoint 中嵌入的 draw.io OLE 对象](docs/images/01-ole-preview-in-powerpoint.png)

**双击弹出离线 draw.io 编辑器** — 独立窗口、官方 draw.io 图标，界面语言跟随系统（图示为简体中文）：

![从 OLE 对象打开的离线 draw.io 编辑器](docs/images/02-offline-editor.png)

**Word 中的插入与激活** — `.docx` 内的矢量预览，以及从 Word 打开的同一离线编辑器：

![Word 中插入的矢量预览](docs/images/03-word-ole-insert.png)

![从 Word 激活的离线编辑器](docs/images/04-word-editor.png)

## 主要特性

- **自包含嵌入对象** — 图形 XML、矢量预览与编辑器资源随文档一起保存；即使未安装本服务器，已保存的文档仍可正常查看。
- **预览由 draw.io 官方导出** — 由随包 draw.io webapp 导出官方 SVG 后转换为矢量 EMF/WMF（不使用手写的 XML→SVG 近似实现），放大不失真；动态注册本机字体别名，中文粗体不失真。
- **完全离线编辑** — WebView2 虚拟域映射、严格 CSP 与外部请求拦截；不访问网络，也无需另装 Inkscape / Java / LibreOffice。
- **界面语言跟随系统** — 编辑器按 Windows 系统显示语言切换（支持 40+ 种 draw.io 语言）。
- **画布自适应内容** — 对象尺寸按绘图内容的实际边界调整。
- **便携安装/卸载** — 默认每用户安装（也支持 `-Machine` 管理员安装），注册前备份 `.drawio` 关联，卸载时原样恢复。

## 从 Release ZIP 安装（推荐）

从 [Releases](https://github.com/kbkpbot/DrawioOleServer/releases/tag/v1.3.2) 下载 `DrawioOleServer-v1.3.2-win-x64.zip`，解压后运行：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\install.ps1
```

卸载（同时恢复原有 `.drawio` 文件关联）：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\install.ps1 -Uninstall
```

> 注意：`v1.3.2` 是当前最新已发布 Release；本仓库主分支还包含 `v1.3.2` 之后的修复（Word 连续两次双击保存回流、Release ZIP 安装布局、COM 接口审核），尚未进入该发行包，请从当前源码构建或等待下一个版本。

运行依赖：Windows 10/11 x64、.NET Framework 4.8、Microsoft Edge WebView2 Evergreen Runtime（不随包分发，缺失时需自行安装）。默认每用户安装不需要管理员权限。

## 使用方法

1. 在 Word / PowerPoint / WPS 中选择「插入 → 对象 → 由文件创建」并选中 `.drawio` 文件（或机器级注册后「新建 → Draw.io Diagram」）。
2. 图形以清晰的矢量对象显示；双击即可打开独立的 draw.io 编辑窗口。Word 中可反复双击编辑、保存并重新打开同一嵌入对象。
3. 编辑后点击「保存并退出」（或保存并关闭编辑窗口），OLE XML、EMF/WMF 预览及容器通知会自动更新。

## 从源码构建

构建依赖：Visual Studio 2022（任意版本，含 MSBuild/Roslyn 与 .NET Framework 4.7.2+ 引用程序集）、Python 3、draw.io Desktop 33.0.9（用于解包 `app.asar`；随包内置 webapp 为 v33.0.9）。工具链通过 `vswhere` 与标准安装路径自动发现；`setup-dependencies.ps1` 也支持 `-Asar <app.asar路径>`、`-VisualStudio <VS路径>` 与 `DRAWIO_OLE_ASAR` 环境变量。

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\setup-dependencies.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File build.ps1 -Target All
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\register.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\verify-registry.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\acceptance.ps1
```

本地生成发行 ZIP：`powershell -NoProfile -ExecutionPolicy Bypass -File scripts\make-release.ps1 -Version v1.3.2`。

`register.ps1` 在注册前备份已有的 `.drawio` 文件关联，卸载时原样恢复。

**关于「插入 → 对象 → 新建」列表**：每用户（HKCU）注册即可使用「由文件创建」和 COM ProgID 自动化，但 Office 的「插入对象」列表框只枚举 `HKLM\SOFTWARE\Classes\CLSID`。若希望列表中出现 **Draw.io Diagram**，请以管理员身份执行机器级安装：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\install.ps1 -Machine
```

安装目录可用 `-Dest <路径>` 指定到任意盘符（卸载时需传入相同的 `-Dest`），例如 `-Machine -Dest D:\Apps\DrawioOleServer`；HKLM 注册会指向该路径。

## 架构

| 组件 | 职责 |
| --- | --- |
| `Program.cs` | STA 消息泵、`CoRegisterClassObject`、30 秒空闲退出 |
| `OleObject*.cs` | `IOleObject`、`IPersistStorage`、`IPersistFile`、`IViewObject2`、`IDataObject` 及原地激活桩 |
| `AdviseHolders.cs` | 托管 OLE 建议连接协议（`SendOnDataChange` / `OnViewChange` / `SaveObject` / `SendOnSave`） |
| `EditorWindow.cs` / `PreviewRenderer.cs` | 静态 WndProc 编辑窗口宿主与隐藏离屏 draw.io SVG 渲染器 |
| `EmbedBridge.cs` | `embed=1&proto=json` postMessage 桥接与离线请求拦截 |
| `PreviewConverter.cs` / `EditorCanvas.cs` / `EditorLanguage.cs` | SVG→矢量 EMF/WMF、内容自适应尺寸、系统语言映射 |
| `OleStorage.cs` / `PersistFile.cs` | 复合文档流与 `.drawio`/`.xml`/`.png` 读取 |

所有 PowerShell 脚本均为纯 ASCII（兼容 Windows PowerShell 5.1）。详细设计、踩坑记录与验收历史见 `docs/HANDOVER.md`、`docs/AGENT-HANDOVER.md` 和 `docs/acceptance-notes.md`。

## 已知限制

- 仅支持 Windows x64。Word、PowerPoint、Excel 与 WPS 的插入、激活、编辑与保存回流均已验证；Word 连续两次双击编辑保存由 `scripts/test-word-reactivate.ps1` 覆盖。实验性 in-process OLE handler（`register.ps1 -UseCustomHandler`）默认不启用，不建议开启。Word 的 COM 诊断路径 `InlineShapes.AddOLEObject('DrawioOle.Document', file, $false)` 仍会创建无容器存储的激活实例，请优先使用「由文件创建 / 新建」界面路径。隐藏的 WebView2 预览渲染器默认附加 `--disable-gpu-sandbox`，以规避部分 Windows 10 / 显卡驱动组合下 GPU 进程沙箱启动被拒（`0xC0000022`）导致的编辑器空白（可用 `DRAWIO_OLE_BROWSER_ARGS` 覆盖）。
- Windows 显示缩放高于 100% 时，PowerPoint 将 `CF_METAFILEPICT` 转为缓存 EMF 的过程中可能把画布放大而记录仍按 96 DPI，导致图形周围出现留白；100% 缩放下预览与内容完全贴合（见 `scripts/verify-content-fit.ps1`）。
- WPS 无法打开文件名包含多个点的 `.drawio` 文件（如 `图1.15_模型火车控制系统.drawio`）；PowerPoint 不受影响。

## 许可证

本项目自身代码采用 Apache-2.0 许可（`LICENSE`）。随包第三方组件：draw.io webapp（Apache-2.0）、SVG.NET（MS-PL）、ExCSS 与 .NET Foundation 的组件（MIT）、Microsoft.Web.WebView2 互操作程序集（Microsoft Edge WebView2 Runtime License Terms；Evergreen Runtime 本身不随包分发）。详见 `NOTICE`、`LICENSE-MS-PL.txt`、`LICENSE-MIT.txt`。
