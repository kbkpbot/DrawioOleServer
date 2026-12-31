# DrawioOleServer — Draw.io OLE Server for Office / WPS

An out-of-process Windows OLE local server that embeds draw.io diagrams into Word, PowerPoint and WPS like Visio objects: a cached **true-vector EMF/WMF preview** when inactive, and a **double-click to open the bundled offline draw.io editor** with save-back to the embedded OLE compound document.

| English | 中文 |
| --- | --- |
| Self-contained OLE object; documents remain portable even if this server is not installed. | 自包含嵌入对象；未安装本服务器仍可正常查看已保存文档。 |
| Previews are exported by the bundled draw.io webapp (no hand-written XML→SVG approximation) and converted to vector EMF/WMF. | 预览图由内嵌 draw.io 导出官方 SVG 后转真矢量 EMF/WMF，放大不失真。 |
| Independent top-level editor window, offline via WebView2 virtual host mapping and strict CSP. | 独立顶层编辑窗口，WebView2 虚拟域映射 + 严格 CSP，完全离线。 |
| Editor UI language follows the Windows display language (40+ draw.io locales). | 编辑器界面语言跟随 Windows 系统显示语言（40+ 种 draw.io 语言）。 |
| C# / .NET Framework 4.8 x64, COM local server (`DrawioOle.Document`). | C# / .NET Framework 4.8 x64，COM 本地服务器（`DrawioOle.Document`）。 |

## Prerequisites

- Windows 10/11 x64, .NET Framework 4.8 runtime, Microsoft Edge WebView2 Evergreen Runtime
- Visual Studio 2022 (any edition) with MSBuild/Roslyn and .NET Framework 4.7.2+ reference assemblies
- Python 3 (to unpack `app.asar`) and draw.io Desktop installed, **or** pass `-Asar <path-to-app.asar>` / `-VisualStudio <path>` to `scripts/setup-dependencies.ps1`

## Quick start

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\setup-dependencies.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File build.ps1 -Target All
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\register.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\verify-registry.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\acceptance.ps1
```

Per-user install/uninstall (no admin required by default):

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\install.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\install.ps1 -Uninstall
```

`register.ps1` backs up the existing `.drawio` file association before registering and restores it exactly on uninstall.

## Architecture

| Component | Responsibility |
| --- | --- |
| `Program.cs` | STA message pump, `CoRegisterClassObject`, idle-based 30 s exit |
| `OleObject*.cs` | `IOleObject`, `IPersistStorage`, `IPersistFile`, `IViewObject2`, `IDataObject`, in-place stubs |
| `AdviseHolders.cs` | Managed OLE advise-holder protocol (`SendOnDataChange` / `OnViewChange` / `SaveObject` / `SendOnSave`) |
| `EditorWindow.cs` / `PreviewRenderer.cs` | Static-WndProc editor host and hidden offscreen draw.io SVG renderer |
| `EmbedBridge.cs` | `embed=1&proto=json` postMessage bridge and offline request filter |
| `PreviewConverter.cs` / `EditorCanvas.cs` / `EditorLanguage.cs` | SVG→vector EMF/WMF, content-adaptive extent, system-language mapping |
| `OleStorage.cs` / `PersistFile.cs` | Compound-document streams and `.drawio`/`.xml`/`.png` readers |

See `docs/HANDOVER.md` (detailed design and pitfalls), `docs/AGENT-HANDOVER.md` (quick-start guardrails) and `docs/acceptance-notes.md` (verification history) — currently in Chinese.

## Known limitations

- Windows x64 only; Word UI path requires manual confirmation (automation hangs even on built-in OLE objects in some environments).
- At Windows display scaling above 100 %, PowerPoint's conversion of `CF_METAFILEPICT` into its cached EMF can double the frame while keeping 96-DPI records, leaving blank margins. At 100 % scaling the preview fits content tightly (verified with `scripts/verify-content-fit.ps1`).
- WPS cannot open `.drawio` file names containing multiple dots (`图1.15_xxx.drawio`); PowerPoint is unaffected.

## License

This project's own code is licensed under Apache-2.0 (`LICENSE`). Bundled third-party components: draw.io webapp (Apache-2.0), SVG.NET (MS-PL), ExCSS and .NET Foundation packages (MIT), Microsoft.Web.WebView2 interop assemblies (Microsoft Edge WebView2 Runtime License Terms; the Evergreen Runtime itself is not redistributed). See `NOTICE`, `LICENSE-MS-PL.txt`, `LICENSE-MIT.txt`.
