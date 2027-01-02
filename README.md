# DrawioOleServer — Draw.io OLE Server for Office / WPS

[English](README.md) | [简体中文](README.zh-CN.md)

An out-of-process Windows OLE local server that embeds draw.io diagrams into Word, PowerPoint, Excel and WPS like Visio objects. An inactive object displays a cached **true-vector EMF/WMF preview**; double-clicking opens an **independent, fully offline draw.io editor**, and saving writes the XML and refreshed preview back into the OLE compound document.

## Screenshots

**Embedded vector preview in PowerPoint** — crisp at any zoom, no external viewer needed:

![Draw.io OLE object embedded in PowerPoint](docs/images/01-ole-preview-in-powerpoint.png)

**Double-click opens the offline draw.io editor** — independent window, official draw.io icon and system-language UI (zh-CN shown):

![Offline draw.io editor opened from the OLE object](docs/images/02-offline-editor.png)

**Word insertion and activation** — vector preview in a `.docx` and the same offline editor opened from Word:

![Vector preview inserted in Word](docs/images/03-word-ole-insert.png)

![Offline editor activated from Word](docs/images/04-word-editor.png)

## Features

- **Self-contained OLE object** — XML, vector preview and editor assets travel inside the document; saved files remain viewable even if the server is not installed.
- **Vector previews from draw.io itself** — previews are exported as official SVG by the bundled draw.io webapp and converted to vector EMF/WMF (no hand-written XML→SVG approximation); zoom stays sharp and CJK text keeps its weight via dynamically registered local font aliases.
- **Offline editing** — WebView2 virtual-host mapping, strict CSP and an external request blocker; no network access, no separate Inkscape/Java/LibreOffice installation.
- **System-language UI** — the editor follows the Windows display language (40+ draw.io locales).
- **Content-adaptive canvas** — object extent follows the actual drawing bounds.
- **Portable installation** — per-user install/uninstall (or `-Machine` for all users) with `.drawio` association backup and restore.

## Install from the release ZIP (recommended)

Download `DrawioOleServer-v1.3.2-win-x64.zip` from [Releases](https://github.com/kbkpbot/DrawioOleServer/releases/tag/v1.3.2), extract it, then run:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\install.ps1
```

To uninstall (restores the previous `.drawio` association):

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\install.ps1 -Uninstall
```

> Note: `v1.3.2` is the latest published Release. This checkout contains post-`v1.3.2` fixes (Word repeated double-click save-back, release ZIP installer layout, COM interface audit) that are not yet in that release artifact; build from this checkout or wait for the next release to get them.

Requirements at runtime: Windows 10/11 x64, .NET Framework 4.8, and the **Microsoft Edge WebView2 Evergreen Runtime** (not redistributed; install it if missing). No administrator rights are needed for the default per-user install.

## Usage

1. In Word / PowerPoint / WPS, choose **Insert → Object → Create from file** and select a `.drawio` file (or **Create new → Draw.io Diagram** after machine-level registration).
2. The diagram appears as a crisp vector object; double-click it to open the draw.io editor window. This also works repeatedly in Word (editing, saving and reopening the same embedded object).
3. Edit the diagram and click **Save & Exit** (or save and close the editor). The OLE XML, EMF/WMF preview and container notifications are updated automatically.

## Build from source

Requirements: Visual Studio 2022 (any edition) with MSBuild/Roslyn and .NET Framework 4.7.2+ reference assemblies, Python 3, and draw.io Desktop 33.0.9 (to unpack its `app.asar`; bundled webapp is v33.0.9). Tools are discovered automatically via `vswhere` and standard install paths; `setup-dependencies.ps1` also accepts `-Asar <path-to-app.asar>`, `-VisualStudio <path>`, and `DRAWIO_OLE_ASAR`.

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\setup-dependencies.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File build.ps1 -Target All
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\register.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\verify-registry.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\acceptance.ps1
```

To create a release ZIP locally: `powershell -NoProfile -ExecutionPolicy Bypass -File scripts\make-release.ps1 -Version v1.3.2`.

`register.ps1` backs up the existing `.drawio` file association before registering and restores it exactly on uninstall.

**Note on the "Insert Object → Create New" list**: per-user (HKCU) registration enables **Create from file** and COM ProgID automation, but Office's *Insert Object* list box enumerates `HKLM\SOFTWARE\Classes\CLSID` only. To make **Draw.io Diagram** appear in that list, run a machine-wide install as Administrator:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\install.ps1 -Machine
```

The install directory is configurable with `-Dest <path>` on any drive (must be repeated on `-Uninstall`), e.g. `-Machine -Dest D:\Apps\DrawioOleServer`; the HKLM registration points to that path.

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

All PowerShell scripts are pure ASCII (Windows PowerShell 5.1 compatible). Detailed design notes, pitfalls, official COM interface audit and verification history are in `docs/HANDOVER.md`, `docs/AGENT-HANDOVER.md`, `docs/com-interface-audit.md` and `docs/acceptance-notes.md` (currently Chinese).

## Known limitations

- Windows x64 only. Word, PowerPoint, Excel and WPS (Writer, Presentation, Spreadsheets) are all verified for insert, activate, edit and save-back; Word repeated double-click editing is covered by `scripts/test-word-reactivate.ps1`. The experimental in-process OLE handler (`register.ps1 -UseCustomHandler`) is disabled by default and not recommended. Word's COM diagnostic path `InlineShapes.AddOLEObject('DrawioOle.Document', file, $false)` still creates an activation instance without container storage; prefer **Create from file** / **Create new** UI paths. The hidden WebView2 preview renderer passes `--disable-gpu-sandbox` by default to work around GPU-process sandbox rejections (`0xC0000022`) on some Windows 10 / driver combinations (override with `DRAWIO_OLE_BROWSER_ARGS`).
- At Windows display scaling above 100 %, PowerPoint's conversion of `CF_METAFILEPICT` into its cached EMF can double the frame while keeping 96-DPI records, leaving blank margins around the drawing. At 100 % scaling the preview fits the content tightly (see `scripts/verify-content-fit.ps1`).
- WPS cannot open `.drawio` file names containing multiple dots (e.g. `图1.15_model.drawio`); PowerPoint is unaffected.

## License

This project's own code is licensed under Apache-2.0 (`LICENSE`). Bundled third-party components: draw.io webapp (Apache-2.0), SVG.NET (MS-PL), ExCSS and .NET Foundation packages (MIT), Microsoft.Web.WebView2 interop assemblies (Microsoft Edge WebView2 Runtime License Terms; the Evergreen Runtime itself is not redistributed). See `NOTICE`, `LICENSE-MS-PL.txt`, `LICENSE-MIT.txt`.
