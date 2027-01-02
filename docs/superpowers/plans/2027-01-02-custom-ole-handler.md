# Custom In-Process OLE Handler Implementation Plan

> **实施状态（2027-01-02）**：DLL 已实现但仅作为 opt-in 实验保留（`register.ps1 -UseCustomHandler`，默认仍为 `InprocHandler32=ole32.dll`）。实测 `DoVerb` 需委派聚合的默认处理程序（直连已加载 EXE 实例会使 Word `SaveAs2` 挂起），启用后 WPS 插入超时，不纳入验收；诊断日志默认关闭，需 `DRAWIO_OLE_HANDLER_LOG=1`。

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Make Word's "Insert → Object → Create from file" activation call `IPersistStorage::Load` on the EXE local server instance, so double-click edits the inserted diagram and saves it back into `.docx` instead of showing the default diagram and producing a 0-byte `oleObject1.bin`.

**Architecture:** Add a small x64 in-process COM handler DLL registered as `InprocHandler32` for the existing CLSID. The handler aggregates `OleCreateDefaultHandler` (preserving OLE cache, advise holders, and drawing) and overrides `IPersistStorage` + `IOleObject::DoVerb` so it caches the container `IStorage`, eagerly creates/loads a dedicated EXE server instance via `CoCreateInstance(CLSCTX_LOCAL_SERVER)` + `IPersistStorage::Load(pStg)`, and routes activationverbs to that loaded instance. Word's default handler can no longer activate an uninitialized EXE instance.

**Tech Stack:** C++17 (MSVC 14.44 `cl.exe`, no ATL required), Windows SDK 10.0.26100 (`ole2.h`, `oleidl.h`, `objidl.h`), `ole32.lib`, `oleaut32.lib`; existing C# .NET Framework 4.8 EXE server; PowerShell build/install scripts.

**Spec:** `docs/acceptance-notes.md` sections "Word「由文件创建」双击显示默认图" and "Word COM SaveAs2 挂起的解决办法"; `docs/AGENT-HANDOVER.md`.

## Global Constraints

- Windows x64 only; target CLSID stays `{9C4A6E10-3B7D-4F25-8A91-2E6D5B8C0F13}`.
- Existing `MiscStatus\1 = 655376` (NO `OLEMISC_RECOMPOSEONRESIZE`).
- All `.ps1` scripts pure ASCII (Windows PowerShell 5.1 compatible), with watchdog timeouts for GUI tests.
- Handler DLL must be installed/registered/uninstalled alongside the EXE by `scripts/install.ps1` and `scripts/register.ps1`.
- Every GUI test must have a watchdog; no more than 3 fix attempts without architectural review.
- Offline WebView2 boundary (`--disable-gpu-sandbox`, strict CSP) remains unchanged.

## Review Focus

1. **Word "Create from file" activation** → new handler test `scripts/test-word-file-insert.ps1`: insert `out/diag115.drawio`, activate, assert editor shows 列车 1 / 道岔 (not `Hello draw.io OLE`), modify + Ctrl+S, SaveAs2, assert `oleObject1.bin > 100` and `image1.emf = 128 B`.
2. **Word "Create new" insertion** → existing `scripts/test-word-edit.ps1` must still pass (handler must not break InitNew path).
3. **PowerPoint / Excel / WPS insertion and edit** → `scripts/acceptance.ps1` must remain `ACCEPTANCE PASS`.
4. **No-server view of saved `.docx`** → `scripts/verify-no-server-view.ps1` and Word reopen after uninstall.
5. **Clean uninstall / registry rollback** → `scripts/register.ps1 -Unregister` restores `InprocHandler32` to `ole32.dll` and removes handler CLSID; existing .drawio association preserved.

---

### Task 1: Build infrastructure for the handler DLL

**Files:**
- Create: `src/OleHandler/DrawioOleHandler.cpp`
- Create: `src/OleHandler/DrawioOleHandler.def`
- Modify: `build.ps1:42-56` (add handler target after Server)
- Test: `build.ps1 -Target All` produces `out/DrawioOleHandler.dll`

**Interfaces:**
- Consumes: MSVC `cl.exe` discovered via `vswhere`, Windows SDK 10.0.26100 include/lib paths.
- Produces: `out/DrawioOleHandler.dll` exporting `DllGetClassObject`, `DllCanUnloadNow`, `DllRegisterServer`, `DllUnregisterServer`, `DllMain`.

- [ ] **Step 1: Write `DrawioOleHandler.def` exporting the 4 COM entry points**
- [ ] **Step 2: Write minimal COM DLL skeleton (`DllMain`, `DllCanUnloadNow`, `DllGetClassObject` returning `E_NOINTERFACE`)**
- [ ] **Step 3: Add `build.ps1` handler compile step using `cl.exe /LD /nologo /O2 /EHsc /DUNICODE` with `ole32.lib oleaut32.lib`**
- [ ] **Step 4: Run `powershell -NoProfile -ExecutionPolicy Bypass -File build.ps1 -Target All`; assert `out/DrawioOleHandler.dll` exists and `dumpbin /exports` lists the 4 functions**
- [ ] **Step 5: Commit**

### Task 2: Aggregation of `OleCreateDefaultHandler` + `IPersistStorage` override

**Files:**
- Modify: `src/OleHandler/DrawioOleHandler.cpp`

**Interfaces:**
- Consumes: `OleCreateDefaultHandler(CLSID_SERVER, ...)`, `IStorage`, `IPersistStorage`, `IOleClientSite`.
- Produces: `CDrawioOleHandler` CoClass (CLSID `{C8B2E4D0-7A1F-4C6B-9E3A-5D2F1B8C7A11}`) implementing non-delegating `IUnknown` and delegating `IPersistStorage`:
  - `Load(IStorage* pStg)`: `AddRef` cache `m_stg`, delegate to default handler, then `CoCreateInstance(CLSID_SERVER, CLSCTX_LOCAL_SERVER, IID_IPersistStorage)` → `m_pServerPS->Load(pStg)` and `m_pServerOle->SetClientSite(...)` (site obtained from default handler's `IOleObject::GetClientSite`).
  - `Save/SaveCompleted/HandsOffStorage/InitNew/IsDirty/GetClassID`: delegate to default handler; forward `Save`/`SaveCompleted`/`HandsOffStorage` to `m_pServerPS` as well so the EXE stays in sync.
  - Log each call to `%TEMP%\drawio-ole-handler.log` (UTF-8/ASCII, with pid/tid) for evidence.

- [ ] **Step 1: Implement `CDrawioOleHandler` with non-delegating `IUnknown` + `IClassFactory`**
- [ ] **Step 2: Aggregate default handler via `OleCreateDefaultHandler`, returning its interfaces for everything except `IPersistStorage` and `IOleObject`**
- [ ] **Step 3: Implement `IPersistStorage::Load` caching `m_stg` and eagerly loading the EXE server instance**
- [ ] **Step 4: Implement remaining `IPersistStorage` methods forwarding to default handler and EXE server**
- [ ] **Step 5: Add file logging; build; assert DLL compiles clean**
- [ ] **Step 6: Commit**

### Task 3: `IOleObject::DoVerb` override + `Close` forwarding

**Files:**
- Modify: `src/OleHandler/DrawioOleHandler.cpp`

**Interfaces:**
- Consumes: `m_pServerOle` (`IOleObject*` on the eagerly loaded EXE instance), default handler `IOleObject*`.
- Produces: `DoVerb` ensures `m_pServerPS->Load(m_stg)` / `SetClientSite` / `SetHostNames` have been called on `m_pServerOle`, then delegates `DoVerb` to `m_pServerOle` (not to the default handler's newly created instance). `Close` forwards to `m_pServerOle` then default handler.

- [ ] **Step 1: Implement `IOleObject` delegating vtable for all 21 methods**
- [ ] **Step 2: Override `DoVerb` to activate the eagerly loaded server instance**
- [ ] **Step 3: Override `Close` to forward to both server and default handler**
- [ ] **Step 4: Build; verify no MSVC warnings/errors**
- [ ] **Step 5: Commit**

### Task 4: Registration / installation / rollback

**Files:**
- Modify: `scripts/register.ps1` (set `InprocHandler32` to installed handler DLL path; register handler CLSID under HKCU/HKLM; add verification in `scripts/verify-registry.ps1`)
- Modify: `scripts/install.ps1` (copy `DrawioOleHandler.dll` to install dir)
- Modify: `scripts/make-release.ps1` (include handler DLL in release stage)

**Interfaces:**
- Consumes: `out/DrawioOleHandler.dll`, existing `$clsid`, `$base`, `-Machine`, `-Dest`.
- Produces: `InprocHandler32` pointing to installed DLL; `-Unregister` restores `ole32.dll` and deletes handler CLSID key.

- [ ] **Step 1: Add handler CLSID constant and install/copy logic in `install.ps1`**
- [ ] **Step 2: Update `register.ps1` to register `CLSID\<handler>` (`InprocServer32`) and set `InprocHandler32` on server CLSID; rollback on `-Unregister`**
- [ ] **Step 3: Update `verify-registry.ps1` to check `InprocHandler32`**
- [ ] **Step 4: Include DLL in `make-release.ps1`**
- [ ] **Step 5: Run `register.ps1` + `verify-registry.ps1`; commit**

### Task 5: Word file-insert end-to-end regression + full acceptance

**Files:**
- Create: `scripts/test-word-file-insert.ps1` (90s watchdog; pure ASCII; inserts `out/diag115.drawio` into Word via `InlineShapes.AddOLEObject('DrawioOle.Document', file, $false)`, activates via `DoVerb(-2)`, asserts editor contains `列车 1` not `Hello draw.io OLE`, modifies + Ctrl+S, SaveAs2, asserts `oleObject1.bin > 100`, `image1.emf = 128 B`, no old shape)
- Modify: `scripts/acceptance.ps1` (add step after `test-word-edit.ps1`)
- Modify: `docs/acceptance-notes.md`, `docs/HANDOVER.md`, `docs/AGENT-HANDOVER.md`, `NOTICE` (describe handler DLL)

- [ ] **Step 1: Write failing `scripts/test-word-file-insert.ps1` against current build (expect fail: Hello draw.io OLE / 0-byte bin)**
- [ ] **Step 2: Run with handler registered; assert PASS with screenshot `out/word-file-handler-editor.png`**
- [ ] **Step 3: Run 9 suites `ALL PASS` and `scripts/acceptance.ps1` → `ACCEPTANCE PASS`**
- [ ] **Step 4: Test `-Unregister`/re-register rollback and no-server `.docx` view**
- [ ] **Step 5: Update docs, commit, tag/release if needed**
