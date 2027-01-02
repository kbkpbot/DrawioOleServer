# OLE 官方接口契约审核（2027-01-01）

依据 Windows SDK `oleidl.h` / `objidl.h` 的接口说明，逐项核对 `src/DrawioOleServer` 的 15 个 COM 接口声明（GUID、vtable 顺序、参数类型与封送）与方法实现，并用 `tests/ComContract.cs`、`tests/ComBoundaryTests.cs`、`tests/BoundaryTests.cs` 做进程内与跨进程双向验证。

## 1. 接口标识与方法顺序

| 接口 | IID | 结果 |
| --- | --- | --- |
| `IClassFactory` | `00000001-0000-0000-C000-000000000046` | 一致 |
| `IOleObject` | `00000112-0000-0000-C000-000000000046` | 21 个方法顺序一致 |
| `IPersistStorage` | `0000010A-0000-0000-C000-000000000046` | 一致 |
| `IPersistFile` | `0000010B-0000-0000-C000-000000000046` | 一致 |
| `IViewObject2` | `00000127-0000-0000-C000-000000000046` | `IViewObject` 6 个方法 + `GetExtent` 一致 |
| `IDataObject` | `0000010E-0000-0000-C000-000000000046` | 一致 |
| `IOleInPlaceObject` / `IOleInPlaceActiveObject` / `IOleInPlaceSite` / `IOleClientSite` | `00000113` / `00000117` / `00000119` / `00000118` | 一致（未使用的 `IOleWindow` 声明已删除） |
| `IAdviseSink` / `IEnumFORMATETC` / `IEnumOLEVERB` | `0000010F` / `00000103` / `00000104` | 一致 |
| `IStorage` / `IStream` | `0000000B` / `0000000C` | 一致 |

关键结构体布局已核对：`FORMATETC`（含 `ptd`）、`STGMEDIUM`（`pUnkForRelease` 按 `IUnknown*` 封送）、`PAINTSTRUCT`（`rgbReserved[32]` 显式定长，x64 为 72 字节）、`MSG`、`OLEINPLACEFRAMEINFO`、`OLEVERB`、`METAFILEPICT`。

## 2. 审核发现与整改

| # | 官方依据 | 原实现问题 | 整改 |
| --- | --- | --- | --- |
| 1 | [IOleObject::GetClipboardData](https://learn.microsoft.com/en-us/windows/win32/api/oleidl/nf-oleidl-ioleobject-getclipboarddata)：`[out] IDataObject **ppDataObject`，必须返回 `IDataObject*` | `ComInterfaces.cs` 声明为 `out IntPtr`，实现返回 `Marshal.GetIUnknownForObject(this)`；跨进程调用方按 `IDataObject` vtable 偏移调用会错位命中 `IOleObject` 方法 | 接口改为 `[MarshalAs(UnmanagedType.Interface)] out IDataObject`，实现返回 `(IDataObject)this`；新增跨进程 `GetClipboardData` 后调用 `QueryGetData` 的契约测试 |
| 2 | [IPersistFile::GetCurFile](https://learn.microsoft.com/en-us/windows/win32/api/objidl/nf-objidl-ipersistfile-getcurfile)：无当前文件时返回 `S_FALSE` 与默认保存提示（如 `*.txt`），仅错误时返回 `E_FAIL` + NULL；`SaveCompleted` 可绑定新文件；`Save(NULL, TRUE)` 保存到当前文件 | 无文件时返回 `E_FAIL` + NULL；`SaveCompleted` 空实现；`Save(NULL, 1)` 抛异常 | `GetCurFile` 返回 `S_FALSE` + `"*.drawio"`（CoTaskMem 分配）；`SaveCompleted(path)` 更新当前文件；`Save(NULL, TRUE)` 写入当前文件，`Save(NULL, FALSE)` 返回 `E_INVALIDARG` |
| 3 | [IPersistStorage::Save](https://learn.microsoft.com/en-us/windows/win32/api/objidl/nf-objidl-ipersiststorage-save) / [SaveCompleted](https://learn.microsoft.com/en-us/windows/win32/api/objidl/nf-objidl-ipersiststorage-savecompleted) / [HandsOffStorage](https://learn.microsoft.com/en-us/windows/win32/api/objidl/nf-objidl-ipersiststorage-handsoffstorage)：`Save` 不调用 `IStorage::Commit`、不写 CLSID，且进入 NoScribble 模式，须等 `SaveCompleted` 回到 Normal 才能继续写存储；`SaveCompleted(NULL)` 从 HandsOff/NoScribble 回到 Normal | 未跟踪存储模式，`SaveStorageNow` 可能在 NoScribble 期写 `m_stg` | 增加 `StorageMode`（Normal / NoScribble / HandsOff）状态机：`InitNew`/`Load`→Normal，`Save`→NoScribble，`SaveCompleted`→Normal（非 NULL 时更新存储），`HandsOffStorage`→HandsOff 并释放；`SaveStorageNow` 仅在 Normal 下写入 |
| 4 | [IViewObject::Draw](https://learn.microsoft.com/en-us/windows/win32/api/oleidl/nf-oleidl-iviewobject-draw)：`lprcBounds == NULL` 仅对无窗口就地激活对象合法，其余情况须返回 `E_INVALIDARG`；`pvAspect` 须为 NULL | 窗口化对象却对 NULL bounds/DC 返回 `S_OK` | `lindex != -1` 返回 `DV_E_LINDEX`，`pvAspect`/`hdcDraw`/`lprcBounds` 为空返回 `E_INVALIDARG` |
| 5 | [IViewObject::Unfreeze](https://learn.microsoft.com/en-us/windows/win32/api/oleidl/nf-oleidl-iviewobject-unfreeze)：对象未冻结时返回 `OLE_E_NOCONNECTION`；[ADVF](https://learn.microsoft.com/en-us/windows/win32/api/objidl/ne-objidl-advf)：`ADVF_NODATA`、`ADVF_DATAONSTOP` 对视图通知无效 | `Freeze` 返回 `E_NOTIMPL`，`Unfreeze` 却返回 `S_OK`；`SetAdvise` 仅拒绝 `ADVF_NODATA` | `Unfreeze` 返回 `OLE_E_NOCONNECTION`；`SetAdvise` 拒绝 `ADVF_NODATA \| ADVF_DATAONSTOP` |
| 6 | [IEnumXXXX::Next](https://learn.microsoft.com/en-us/windows/win32/api/objidl/nf-objidl-ienumformatetc-next)：`pceltFetched == NULL` 仅允许 `celt == 1`；`rgelt` 必须指向 `celt` 个元素的缓冲区 | 未校验空指针，`rgelt == NULL` 会触发 `AccessViolationException` 导致进程崩溃 | 两个枚举器均校验 `celt > 0 && rgelt == NULL → E_POINTER`、`celt > 1 && pceltFetched == NULL → E_INVALIDARG` |
| 7 | [IOleObject::GetUserType](https://learn.microsoft.com/en-us/windows/win32/api/oleidl/nf-oleidl-ioleobject-getusertype) / [USERCLASSTYPE](https://learn.microsoft.com/en-us/windows/win32/api/oleidl/ne-oleidl-userclasstype) | 忽略 `dwFormOfType`，任何取值都返回 `"Draw.io Diagram"` | `FULL`→`Draw.io Diagram`、`SHORT`→`Draw.io`、`APPNAME`→`DrawioOleServer`，其他值返回 `E_INVALIDARG` + NULL |
| 8 | [IOleObject::GetExtent](https://learn.microsoft.com/en-us/windows/win32/api/oleidl/nf-oleidl-ioleobject-getextent) / [SetExtent](https://learn.microsoft.com/en-us/windows/win32/api/oleidl/nf-oleidl-ioleobject-setextent) | `GetExtent` 已拒绝非法 aspect，`SetExtent` 对非法 aspect 返回 `S_OK` | `SetExtent` 非 `DVASPECT_CONTENT` 返回 `E_INVALIDARG` |

## 3. 经核对后保持的设计

- **`IDataObject::DAdvise` 的宽松 advf 校验**：[DAdvise 文档](https://learn.microsoft.com/en-us/windows/win32/api/objidl/nf-objidl-idataobject-dadvise)要求接受 OLE 的「通配符建议」（`cf=0, dwAspect=-1, lindex=-1, tymed=-1, ADVF_NODATA`）；实测 PowerPoint 还会传入带高位保留标志的 `advf=0xC0000002`。因此只校验 `lindex == -1` 与 sink 非空，不拒绝未知 `advf` 位。
- **`GetData` / `QueryGetData` 不强制 `lindex == -1`**：部分调用方（含 COM 契约测试）以 C# 默认 `lindex=0` 构造 `FORMATETC`，强行拒绝会破坏正常取数。
- **`IOleObject::Close(OLECLOSE_PROMPTSAVE)`**：文档要求脏对象提示用户。本服务器的编辑器自身在关闭时提供 32 语言「是/否/取消」确认，容器自动化调用 `Close(2)` 时静默 `SaveObject` 更稳妥，避免在 RPC 线程弹模态框。
- **`IOleObject::GetMoniker`**：链接相关可选方法；无 moniker 时对 `OLEGETMONIKER_ONLYIFTHERE` 返回 `S_OK` + NULL，其余返回 `MK_E_UNAVAILABLE`。
- **`IOleObject::EnumAdvise` / `IDataObject::EnumDAdvise`**：声明 `OLE_E_ADVISENOTSUPPORTED`（已实现 Advise 协议，不提供连接枚举器）。
- **`IPersistStorage::Save` 写入 CLSID**：`OleSave` 通常负责写 CLSID，但直接调用 `Save` 的容器也存在；多写一次 `WriteClassStg` 幂等且无害。

## 3.1 2027-01-02 代码审核修正

- `IViewObject::Draw` 末参数 `dwContinue` 由 `uint` 改为 `UIntPtr`（`oleidl.h` 为 `ULONG_PTR`）。
- `IStream::Seek` 的 `plibNewPosition` 改为 `out ulong`；`IStream::CopyTo` 的 `pcbRead`/`pcbWritten` 改为 `out ulong`（`ULARGE_INTEGER` 为 8 字节）。
- `IOleInPlaceSite::GetWindowContext` 的 `lpFrameInfo` 改为 `ref`（`[in,out]`）；`Scroll` 改为按值传入 `SIZE scrollExtant`。
- `IOleObject::GetMoniker` 仅对 `OLEGETMONIKER_ONLYIFTHERE (1)` 返回 `S_OK + NULL`，其余（含 `UNASSIGN=3`）返回 `MK_E_UNAVAILABLE`。
- `IOleObject::DoVerb` 将 `EditorWindow.Open` 与 `OnShowWindow(true)` 纳入 `try/catch`，去掉不可达的 `try`。
- `OLEMISC` 常量按 `oleidl.h` 更正命名：删除未使用且不存在的 `OLEMISC_INSERTABLE`/`OLEMISC_RECOMPOSEONRESIZE`，`0x20000`/`0x80000` 更正为 `OLEMISC_SETCLIENTSITEFIRST`/`OLEMISC_IGNOREACTIVATEWHENVISIBLE`，保留 `GetMiscStatus` 数值 `655376` 不变。
- 删除未使用的 `BITMAPINFO`/`BITMAPINFOHEADER`/`IOleWindow` 声明与 `EmfToWmf` 调试日志；`IDataObject::DAdvise`/`IViewObject2::SetAdvise` 的 `pAdvSink` 保持 `IntPtr` 并在实现内 `Marshal.GetObjectForIUnknown` 包装（指针宽度与 `IAdviseSink*` ABI 相同）。
- 测试同步更新并新增 `GetMoniker(UNASSIGN)` 断言。

## 4. 验证

- 9 个单元测试套件 `ALL PASS`（含新增的跨进程 `GetClipboardData`、`IPersistFile` 文件绑定、`IPersistStorage` 模式机、枚举器空指针、`GetUserType` 变体等断言）。
- `scripts/acceptance.ps1` → `ACCEPTANCE PASS`（Word 插入/缩放、PowerPoint/WPS/Excel 端到端、离线流量实证、无服务器查看）。
- 服务端日志确认 Word 编辑保存序列仍为 `SaveStorageNow: wrote ...` → `IPersistStorage.Save fSameAsLoad=1` → `SaveCompleted stg=False`（Normal 模式）。
