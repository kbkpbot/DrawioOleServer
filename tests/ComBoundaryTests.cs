using System;
using System.IO;
using System.Runtime.InteropServices;
using DrawioOleServer;

// COM interface boundary tests against the in-process DrawioOleObject:
// invalid aspects/formats, advise holder edge cases, close/save semantics,
// null out pointers and IPersistFile/IPersistStorage/IPersistFile failure paths.
static class ComBoundaryTests
{
    sealed class SaveSite : IOleClientSite
    {
        public int SaveCalls;
        public int SaveObject() { SaveCalls++; return Native.S_OK; }
        public int GetMoniker(uint dwAssign, uint dwWhichMoniker, out IntPtr ppmk) { ppmk = IntPtr.Zero; return Native.E_NOTIMPL; }
        public int GetContainer(out IntPtr ppContainer) { ppContainer = IntPtr.Zero; return Native.E_NOTIMPL; }
        public int ShowObject() { return Native.S_OK; }
        public int OnShowWindow(int fShow) { return Native.S_OK; }
        public int RequestNewObjectLayout() { return Native.S_OK; }
    }

    sealed class Sink : IAdviseSink
    {
        public int DataChanges, ViewChanges, Saves, Closes;
        public uint LastTymed = 999;
        public short LastCf = -1;
        public int OnDataChange(ref Native.FORMATETC pFormatetc, ref Native.STGMEDIUM pStgMedium)
        {
            DataChanges++;
            LastTymed = pStgMedium.tymed;
            LastCf = pFormatetc.cfFormat;
            return 0;
        }
        public int OnViewChange(uint dwAspect, int lindex) { ViewChanges++; return 0; }
        public int OnRename(IntPtr pmk) { return 0; }
        public int OnSave() { Saves++; return 0; }
        public int OnClose() { Closes++; return 0; }
    }

    public static int Run()
    {
        TestQueryAndCanonical();
        TestDataAdviseAndEnums();
        TestOleObjectBoundaries();
        TestCloseSaveSemantics();
        TestPersistBoundaries();
        TestViewObjectBoundaries();
        Console.WriteLine("  OK COM boundary suite");
        return 0;
    }

    static void TestQueryAndCanonical()
    {
        var obj = new DrawioOleObject();
        var data = (IDataObject)obj;

        Native.FORMATETC q = new Native.FORMATETC {
            cfFormat = Native.CF_ENHMETAFILE, dwAspect = 2, lindex = -1, tymed = Native.TYMED_ENHMF
        };
        RunTests.Assert(data.QueryGetData(ref q) == Native.DV_E_ASPECT, "QueryGetData rejects non-content aspect");

        q = new Native.FORMATETC {
            cfFormat = 9999, dwAspect = Native.DVASPECT_CONTENT, lindex = -1, tymed = Native.TYMED_HGLOBAL
        };
        RunTests.Assert(data.QueryGetData(ref q) == Native.DV_E_FORMATETC, "QueryGetData rejects unknown format");

        q = new Native.FORMATETC {
            cfFormat = Native.CF_ENHMETAFILE, dwAspect = Native.DVASPECT_CONTENT, lindex = -1, tymed = Native.TYMED_HGLOBAL
        };
        RunTests.Assert(data.QueryGetData(ref q) == Native.DV_E_TYMED, "QueryGetData rejects wrong tymed");

        q = new Native.FORMATETC {
            cfFormat = Native.CF_METAFILEPICT, dwAspect = Native.DVASPECT_CONTENT, lindex = -1, tymed = 0
        };
        RunTests.Assert(data.QueryGetData(ref q) == Native.DV_E_TYMED, "QueryGetData rejects zero tymed");

        q = new Native.FORMATETC {
            cfFormat = Native.CF_METAFILEPICT, dwAspect = Native.DVASPECT_CONTENT, lindex = -1,
            tymed = Native.TYMED_MFPICT | Native.TYMED_ENHMF
        };
        RunTests.Assert(data.QueryGetData(ref q) == Native.S_OK, "QueryGetData accepts tymed bitmask");

        q = new Native.FORMATETC {
            cfFormat = Native.CF_UNICODETEXT, dwAspect = Native.DVASPECT_CONTENT, lindex = -1, tymed = Native.TYMED_HGLOBAL
        };
        RunTests.Assert(data.QueryGetData(ref q) == Native.S_OK, "QueryGetData accepts Unicode text");
        q.cfFormat = DrawioOleObject.EmbeddedClipboardFormat;
        RunTests.Assert(data.QueryGetData(ref q) == Native.S_OK, "QueryGetData accepts embedded object format");
        q.cfFormat = DrawioOleObject.ObjectDescriptorClipboardFormat;
        RunTests.Assert(data.QueryGetData(ref q) == Native.S_OK, "QueryGetData accepts object descriptor format");

        // GetCanonicalFormatEtc copies the request but clears the caller-owned ptd pointer.
        Native.FORMATETC cin = new Native.FORMATETC {
            cfFormat = Native.CF_METAFILEPICT, ptd = new IntPtr(0x4321),
            dwAspect = Native.DVASPECT_CONTENT, lindex = 7, tymed = Native.TYMED_MFPICT
        };
        Native.FORMATETC cout;
        RunTests.Assert(data.GetCanonicalFormatEtc(ref cin, out cout) == Native.DATA_S_SAMEFORMATETC,
            "GetCanonicalFormatEtc returns DATA_S_SAMEFORMATETC");
        RunTests.Assert(cout.ptd == IntPtr.Zero && cout.cfFormat == cin.cfFormat &&
            cout.dwAspect == cin.dwAspect && cout.lindex == cin.lindex && cout.tymed == cin.tymed,
            "GetCanonicalFormatEtc copies fields with ptd=NULL");
        RunTests.Assert(cin.ptd == new IntPtr(0x4321), "GetCanonicalFormatEtc leaves input untouched");

        Native.FORMATETC xfer = new Native.FORMATETC {
            cfFormat = Native.CF_ENHMETAFILE, dwAspect = Native.DVASPECT_CONTENT,
            lindex = -1, tymed = Native.TYMED_ENHMF
        };
        Native.STGMEDIUM med = new Native.STGMEDIUM();
        RunTests.Assert(data.GetDataHere(ref xfer, ref med) == Native.DV_E_FORMATETC,
            "GetDataHere returns DV_E_FORMATETC");
        RunTests.Assert(data.SetData(ref xfer, ref med, 0) == Native.E_NOTIMPL,
            "SetData returns E_NOTIMPL");
        Console.WriteLine("  OK QueryGetData / GetCanonicalFormatEtc boundaries");
    }

    static void TestDataAdviseAndEnums()
    {
        var obj = new DrawioOleObject();
        var data = (IDataObject)obj;

        Native.FORMATETC valid = new Native.FORMATETC {
            cfFormat = Native.CF_METAFILEPICT, dwAspect = Native.DVASPECT_CONTENT,
            lindex = -1, tymed = Native.TYMED_MFPICT
        };
        var sinkA = new Sink();
        IntPtr unkA = Marshal.GetIUnknownForObject(sinkA);
        try
        {
            uint cookie;
            Native.FORMATETC badIndex = valid;
            badIndex.lindex = 0;
            RunTests.Assert(data.DAdvise(ref badIndex, 0, unkA, out cookie) == Native.DV_E_LINDEX && cookie == 0,
                "DAdvise rejects lindex != -1");
            RunTests.Assert(data.DAdvise(ref valid, 0, IntPtr.Zero, out cookie) == Native.E_INVALIDARG && cookie == 0,
                "DAdvise rejects null sink");
            RunTests.Assert(data.DAdvise(ref valid, 0, unkA, out cookie) == Native.S_OK && cookie != 0,
                "DAdvise registers sink with cookie");
            RunTests.Assert(sinkA.DataChanges == 0, "DAdvise without PRIMEFIRST does not fire immediately");
            RunTests.Assert(data.DUnadvise(cookie) == Native.S_OK, "DUnadvise valid cookie");
            RunTests.Assert(data.DUnadvise(cookie) == Native.OLE_E_NOCONNECTION, "DUnadvise twice returns OLE_E_NOCONNECTION");
            IntPtr enumAdv;
            RunTests.Assert(data.EnumDAdvise(out enumAdv) == Native.OLE_E_ADVISENOTSUPPORTED && enumAdv == IntPtr.Zero,
                "EnumDAdvise reports unsupported");
        }
        finally { Marshal.Release(unkA); }

        // ADVF_NODATA | ADVF_PRIMEFIRST | ADVF_ONLYONCE delivers one empty medium and removes itself.
        var sinkB = new Sink();
        IntPtr unkB = Marshal.GetIUnknownForObject(sinkB);
        uint bCookie;
        RunTests.Assert(data.DAdvise(ref valid, Native.ADVF_NODATA | Native.ADVF_PRIMEFIRST | Native.ADVF_ONLYONCE,
            unkB, out bCookie) == Native.S_OK, "DAdvise ADVF_NODATA|PRIMEFIRST|ONLYONCE succeeds");
        Marshal.Release(unkB);
        RunTests.Assert(sinkB.DataChanges == 1 && sinkB.LastTymed == 0 && sinkB.LastCf == Native.CF_METAFILEPICT,
            "ONLYONCE delivered exactly one TYMED_NULL OnDataChange");
        RunTests.Assert(data.DUnadvise(bCookie) == Native.OLE_E_NOCONNECTION,
            "ONLYONCE connection removed after delivery");

        IEnumFORMATETC dir0;
        RunTests.Assert(data.EnumFormatEtc(0, out dir0) == Native.E_NOTIMPL, "EnumFormatEtc rejects direction 0");
        IEnumFORMATETC dir2;
        RunTests.Assert(data.EnumFormatEtc(2, out dir2) == Native.E_NOTIMPL, "EnumFormatEtc rejects direction 2");
        IEnumFORMATETC dir1;
        RunTests.Assert(data.EnumFormatEtc(1, out dir1) == Native.S_OK && dir1 != null, "EnumFormatEtc accepts DATADIR_GET");
        if (Marshal.IsComObject(dir1)) Marshal.ReleaseComObject(dir1);
        Console.WriteLine("  OK data advise / enum boundaries");
    }

    static void TestOleObjectBoundaries()
    {
        var obj = new DrawioOleObject();
        var ole = (IOleObject)obj;

        Native.SIZE size;
        RunTests.Assert(ole.GetExtent(2, out size) == Native.E_INVALIDARG && size.cx == 0 && size.cy == 0,
            "GetExtent rejects non-content aspect with E_INVALIDARG");
        RunTests.Assert(ole.GetExtent(0, out size) == Native.E_INVALIDARG, "GetExtent rejects aspect 0");
        RunTests.Assert(ole.GetExtent(Native.DVASPECT_CONTENT, out size) == Native.S_OK &&
            size.cx == EditorCanvas.DefaultExtent.cx && size.cy == EditorCanvas.DefaultExtent.cy,
            "GetExtent returns default extent");

        Native.SIZE badAspectSize = new Native.SIZE { cx = 12345, cy = 6789 };
        RunTests.Assert(ole.SetExtent(2, ref badAspectSize) == Native.E_INVALIDARG &&
            obj.Extent.cx == EditorCanvas.DefaultExtent.cx && !obj.ExtentFromContainer,
            "SetExtent with invalid aspect returns E_INVALIDARG and does not change extent");
        Native.SIZE zero = new Native.SIZE { cx = 0, cy = 100 };
        ole.SetExtent(Native.DVASPECT_CONTENT, ref zero);
        RunTests.Assert(obj.Extent.cx == EditorCanvas.DefaultExtent.cx && !obj.ExtentFromContainer,
            "SetExtent with zero width is ignored");
        Native.SIZE negative = new Native.SIZE { cx = -1, cy = -1 };
        ole.SetExtent(Native.DVASPECT_CONTENT, ref negative);
        RunTests.Assert(obj.Extent.cx == EditorCanvas.DefaultExtent.cx, "SetExtent with negative size is ignored");

        Native.SIZE custom = new Native.SIZE { cx = 12000, cy = 7000 };
        RunTests.Assert(ole.SetExtent(Native.DVASPECT_CONTENT, ref custom) == Native.S_OK &&
            obj.ExtentFromContainer && obj.Extent.cx == 12000 && obj.Extent.cy == 7000,
            "SetExtent stores container extent");
        obj.UpdateContentExtentPx(400, 300);
        RunTests.Assert(!obj.ExtentFromContainer && obj.Extent.cx == obj.ContentExtent.cx && obj.Extent.cx != 12000,
            "content update restores content-adaptive extent");

        uint status;
        RunTests.Assert(ole.GetMiscStatus(2, out status) == Native.DV_E_ASPECT && status == 0,
            "GetMiscStatus rejects non-content aspect");
        RunTests.Assert(ole.GetMiscStatus(0, out status) == Native.DV_E_ASPECT, "GetMiscStatus rejects aspect 0");
        // OLEMISC_RECOMPOSEONRESIZE (0x1) is intentionally excluded: Word treats it as a
        // fixed-extent recompose hint and refuses InlineShape.Width/Height changes.
        RunTests.Assert(ole.GetMiscStatus(Native.DVASPECT_CONTENT, out status) == Native.S_OK &&
            status == (Native.OLEMISC_SETCLIENTSITEFIRST | Native.OLEMISC_IGNOREACTIVATEWHENVISIBLE |
                       Native.OLEMISC_CANTLINKINSIDE) && status == 655376,
            "GetMiscStatus returns registered flags without RECOMPOSEONRESIZE");

        Guid clsid;
        RunTests.Assert(ole.GetUserClassID(out clsid) == Native.S_OK && clsid == Program.CLSID,
            "GetUserClassID returns server CLSID");
        IntPtr typePtr;
        RunTests.Assert(ole.GetUserType(1, out typePtr) == Native.S_OK && typePtr != IntPtr.Zero,
            "GetUserType returns string pointer");
        string userType = Marshal.PtrToStringUni(typePtr);
        Marshal.FreeCoTaskMem(typePtr);
        RunTests.Assert(userType == "Draw.io Diagram", "GetUserType FULL text");
        RunTests.Assert(ole.GetUserType(2, out typePtr) == Native.S_OK &&
            Marshal.PtrToStringUni(typePtr) == "Draw.io", "GetUserType SHORT text");
        Marshal.FreeCoTaskMem(typePtr);
        RunTests.Assert(ole.GetUserType(3, out typePtr) == Native.S_OK &&
            Marshal.PtrToStringUni(typePtr) == "DrawioOleServer", "GetUserType APPNAME text");
        Marshal.FreeCoTaskMem(typePtr);
        RunTests.Assert(ole.GetUserType(99, out typePtr) == Native.E_INVALIDARG && typePtr == IntPtr.Zero,
            "GetUserType rejects unknown form");

        IntPtr moniker;
        RunTests.Assert(ole.GetMoniker(1 /*ONLYIFTHERE*/, 1, out moniker) == Native.S_OK && moniker == IntPtr.Zero,
            "GetMoniker ONLYIFTHERE reports no moniker");
        RunTests.Assert(ole.GetMoniker(0, 1, out moniker) == Native.MK_E_UNAVAILABLE && moniker == IntPtr.Zero,
            "GetMoniker without assign fails MK_E_UNAVAILABLE");
        RunTests.Assert(ole.GetMoniker(3 /*UNASSIGN*/, 1, out moniker) == Native.MK_E_UNAVAILABLE && moniker == IntPtr.Zero,
            "GetMoniker UNASSIGN fails MK_E_UNAVAILABLE");
        RunTests.Assert(ole.SetMoniker(1, IntPtr.Zero) == Native.S_OK, "SetMoniker is a no-op");
        RunTests.Assert(ole.InitFromData(IntPtr.Zero, 0, 0) == Native.E_NOTIMPL, "InitFromData not implemented");
        RunTests.Assert(ole.Update() == Native.S_OK, "Update succeeds");
        RunTests.Assert(ole.SetColorScheme(IntPtr.Zero) == Native.S_OK, "SetColorScheme succeeds");

        IDataObject clip;
        Native.FORMATETC clipFmt = new Native.FORMATETC {
            cfFormat = Native.CF_UNICODETEXT, dwAspect = Native.DVASPECT_CONTENT,
            lindex = -1, tymed = Native.TYMED_HGLOBAL
        };
        RunTests.Assert(ole.GetClipboardData(0, out clip) == Native.S_OK && clip != null &&
            clip.QueryGetData(ref clipFmt) == Native.S_OK,
            "GetClipboardData returns a usable IDataObject");
        if (clip != null && Marshal.IsComObject(clip)) Marshal.ReleaseComObject(clip);
        RunTests.Assert(ole.DoVerb(12345, IntPtr.Zero, null, 0, IntPtr.Zero, IntPtr.Zero) == Native.E_NOTIMPL,
            "DoVerb rejects unknown verb");
        RunTests.Assert(ole.DoVerb(Native.OLEIVERB_SHOW, IntPtr.Zero, null, 0, IntPtr.Zero, IntPtr.Zero) == Native.S_OK &&
            !EditorWindow.IsOpen(obj), "DoVerb SHOW does not open editor");

        uint conn;
        RunTests.Assert(ole.Advise(null, out conn) == Native.E_INVALIDARG && conn == 0, "Advise rejects null sink");
        RunTests.Assert(ole.Unadvise(424242) == Native.OLE_E_NOCONNECTION, "Unadvise unknown cookie");
        IntPtr enumAdv;
        RunTests.Assert(ole.EnumAdvise(out enumAdv) == Native.OLE_E_ADVISENOTSUPPORTED && enumAdv == IntPtr.Zero,
            "EnumAdvise reports unsupported");
        var sink = new Sink();
        RunTests.Assert(ole.Advise(sink, out conn) == Native.S_OK && conn != 0, "Advise registers sink");
        RunTests.Assert(ole.Unadvise(conn) == Native.S_OK, "Unadvise registered sink");

        IEnumOLEVERB verbs;
        RunTests.Assert(ole.EnumVerbs(out verbs) == Native.S_OK && verbs != null, "EnumVerbs returns enumerator");
        if (Marshal.IsComObject(verbs)) Marshal.ReleaseComObject(verbs);
        Console.WriteLine("  OK IOleObject boundaries");
    }

    static void TestCloseSaveSemantics()
    {
        // OLECLOSE_NOSAVE must never call SaveObject even when dirty.
        var site1 = new SaveSite();
        var o1 = new DrawioOleObject();
        var ole1 = (IOleObject)o1;
        RunTests.Assert(ole1.SetClientSite(site1) == Native.S_OK, "SetClientSite");
        IOleClientSite outSite;
        RunTests.Assert(ole1.GetClientSite(out outSite) == Native.S_OK && ReferenceEquals(outSite, site1),
            "GetClientSite returns same site");
        RunTests.Assert(o1.IsDirty() == Native.S_OK, "New object starts dirty");
        RunTests.Assert(ole1.Close(1 /*OLECLOSE_NOSAVE*/) == Native.S_OK, "Close NOSAVE succeeds");
        RunTests.Assert(site1.SaveCalls == 0, "OLECLOSE_NOSAVE skips SaveObject");
        RunTests.Assert(ole1.Close(1) == Native.S_OK, "Second Close is idempotent");
        RunTests.Assert(ole1.GetClientSite(out outSite) == Native.S_OK && outSite == null,
            "Close releases client site");

        // OLECLOSE_SAVEIFDIRTY (=0) and OLECLOSE_PROMPTSAVE (=2) call SaveObject when dirty.
        var site2 = new SaveSite();
        var o2 = new DrawioOleObject();
        RunTests.Assert(((IOleObject)o2).SetClientSite(site2) == Native.S_OK, "SetClientSite 2");
        RunTests.Assert(((IOleObject)o2).Close(0) == Native.S_OK, "Close SAVEIFDIRTY succeeds");
        RunTests.Assert(site2.SaveCalls == 1, "OLECLOSE_SAVEIFDIRTY calls SaveObject when dirty");

        var site3 = new SaveSite();
        var o3 = new DrawioOleObject();
        RunTests.Assert(((IOleObject)o3).SetClientSite(site3) == Native.S_OK, "SetClientSite 3");
        RunTests.Assert(((IOleObject)o3).Close(2) == Native.S_OK, "Close PROMPTSAVE succeeds");
        RunTests.Assert(site3.SaveCalls == 1, "OLECLOSE_PROMPTSAVE calls SaveObject when dirty");

        // Clean object: SAVEIFDIRTY must not save.
        var site4 = new SaveSite();
        var o4 = new DrawioOleObject();
        string tmp = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "boundary-clean.drawio");
        RunTests.Assert(((IOleObject)o4).SetClientSite(site4) == Native.S_OK, "SetClientSite 4");
        RunTests.Assert(((IPersistFile)o4).Save(tmp, 1) == Native.S_OK, "Save marks object clean");
        RunTests.Assert(o4.IsDirty() == Native.S_FALSE, "Object clean after Save");
        RunTests.Assert(((IOleObject)o4).Close(0) == Native.S_OK, "Close SAVEIFDIRTY on clean object");
        RunTests.Assert(site4.SaveCalls == 0, "OLECLOSE_SAVEIFDIRTY skips SaveObject when clean");
        try { File.Delete(tmp); } catch { }
        Console.WriteLine("  OK close/save semantics");
    }

    static void TestPersistBoundaries()
    {
        var obj = new DrawioOleObject();
        var persistStorage = (IPersistStorage)obj;
        Guid g;
        RunTests.Assert(persistStorage.GetClassID(out g) == Native.S_OK && g == Program.CLSID,
            "IPersistStorage.GetClassID");
        RunTests.Assert(persistStorage.SaveCompleted(null) == Native.S_OK, "SaveCompleted succeeds");
        RunTests.Assert(persistStorage.HandsOffStorage() == Native.S_OK, "HandsOffStorage succeeds");

        var fobj = new DrawioOleObject();
        var pf = (IPersistFile)fobj;
        IntPtr cur;
        RunTests.Assert(pf.GetCurFile(out cur) == Native.S_FALSE && cur != IntPtr.Zero &&
            Marshal.PtrToStringUni(cur) == "*.drawio",
            "GetCurFile returns default save prompt before any file is bound");
        Marshal.FreeCoTaskMem(cur);
        RunTests.Assert(pf.Load("", 0) == Native.E_FAIL, "Load empty path fails");
        RunTests.Assert(pf.Load(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "boundary-missing.drawio"), 0) == Native.E_FAIL,
            "Load missing file fails");

        string dir = AppDomain.CurrentDomain.BaseDirectory;
        string txt = Path.Combine(dir, "boundary-load-unsupported.txt");
        File.WriteAllText(txt, "hello");
        RunTests.Assert(pf.Load(txt, 0) == Native.E_FAIL, "Load unsupported extension fails");
        string bad = Path.Combine(dir, "boundary-load-bad.drawio");
        File.WriteAllText(bad, "not a diagram");
        RunTests.Assert(pf.Load(bad, 0) == Native.E_FAIL, "Load malformed .drawio fails");

        RunTests.Assert(pf.GetClassID(out g) == Native.S_OK && g == Program.CLSID, "IPersistFile.GetClassID");
        RunTests.Assert(fobj.IsDirty() == Native.S_OK, "Fresh object is dirty");
        RunTests.Assert(((IOleObject)fobj).IsUpToDate() == Native.S_FALSE, "Fresh object is not up to date");

        string out1 = Path.Combine(dir, "boundary-save1.drawio");
        RunTests.Assert(pf.Save(out1, 0) == Native.S_OK, "Save with fRemember=0 succeeds");
        string written = File.ReadAllText(out1, System.Text.Encoding.UTF8);
        RunTests.Assert(written.Contains("<mxfile") && written.Contains("Hello draw.io OLE"),
            "Saved .drawio contains diagram XML");
        IntPtr curAfter;
        RunTests.Assert(pf.GetCurFile(out curAfter) == Native.S_FALSE && curAfter != IntPtr.Zero &&
            Marshal.PtrToStringUni(curAfter) == "*.drawio",
            "Save fRemember=0 does not bind current file");
        Marshal.FreeCoTaskMem(curAfter);
        RunTests.Assert(fobj.IsDirty() == Native.S_FALSE && ((IOleObject)fobj).IsUpToDate() == Native.S_OK,
            "Save clears dirty state");
        RunTests.Assert(pf.IsDirty() == Native.S_FALSE, "IPersistFile.IsDirty mirrors clean state");

        string out2 = Path.Combine(dir, "boundary-save2.drawio");
        RunTests.Assert(pf.Save(out2, 1) == Native.S_OK, "Save with fRemember=1 succeeds");
        IntPtr cur2;
        RunTests.Assert(pf.GetCurFile(out cur2) == Native.S_OK && cur2 != IntPtr.Zero,
            "GetCurFile succeeds after Save fRemember=1");
        string curPath = Marshal.PtrToStringUni(cur2);
        Marshal.FreeCoTaskMem(cur2);
        RunTests.Assert(curPath == out2, "GetCurFile returns bound path");

        // objidl.h: Save(NULL, TRUE) saves to the current file; SaveCompleted can bind a
        // different current file; Save(NULL, FALSE) has no target.
        File.WriteAllText(out2, "stale");
        RunTests.Assert(pf.Save(null, 1) == Native.S_OK &&
            File.ReadAllText(out2).Contains("<mxfile"),
            "Save(NULL, TRUE) writes current file");
        RunTests.Assert(pf.Save(null, 0) == Native.E_INVALIDARG,
            "Save(NULL, FALSE) rejects missing target");
        string out3 = Path.Combine(dir, "boundary-save3.drawio");
        RunTests.Assert(pf.SaveCompleted(out3) == Native.S_OK, "SaveCompleted succeeds");
        IntPtr cur3;
        RunTests.Assert(pf.GetCurFile(out cur3) == Native.S_OK && Marshal.PtrToStringUni(cur3) == out3,
            "SaveCompleted binds new current file");
        Marshal.FreeCoTaskMem(cur3);
        RunTests.Assert(pf.SaveCompleted(null) == Native.S_OK, "SaveCompleted(NULL) succeeds");
        IntPtr cur4;
        RunTests.Assert(pf.GetCurFile(out cur4) == Native.S_OK && Marshal.PtrToStringUni(cur4) == out3,
            "SaveCompleted(NULL) keeps current file");
        Marshal.FreeCoTaskMem(cur4);

        // objidl.h IPersistStorage state machine: Normal -> NoScribble (Save) -> Normal
        // (SaveCompleted) -> HandsOff (HandsOffStorage).
        string stgPath = Path.Combine(dir, "boundary-mode.bin");
        IStorage stg;
        Native.StgCreateDocfile(stgPath, 0x1000 | 0x2 | 0x10, 0, out stg);
        RunTests.Assert(persistStorage.InitNew(stg) == Native.S_OK &&
            obj.CurrentStorageMode == DrawioOleObject.StorageMode.Normal,
            "InitNew enters Normal storage mode");
        RunTests.Assert(persistStorage.Save(stg, 1) == Native.S_OK &&
            obj.CurrentStorageMode == DrawioOleObject.StorageMode.NoScribble,
            "IPersistStorage.Save enters NoScribble mode");
        RunTests.Assert(persistStorage.SaveCompleted(null) == Native.S_OK &&
            obj.CurrentStorageMode == DrawioOleObject.StorageMode.Normal,
            "SaveCompleted(NULL) returns to Normal mode");
        RunTests.Assert(persistStorage.HandsOffStorage() == Native.S_OK &&
            obj.CurrentStorageMode == DrawioOleObject.StorageMode.HandsOff,
            "HandsOffStorage enters HandsOff mode");
        Marshal.ReleaseComObject(stg);
        try { File.Delete(stgPath); } catch { }

        string invalidPath = Path.Combine(dir, "boundary-no-such-dir", "file.drawio");
        RunTests.Assert(pf.Save(invalidPath, 1) == Native.E_FAIL, "Save to missing directory fails");
        Console.WriteLine("  OK IPersistStorage / IPersistFile boundaries");
    }

    static void TestViewObjectBoundaries()
    {
        var obj = new DrawioOleObject();
        var view = (IViewObject2)obj;
        IntPtr pa = Marshal.AllocHGlobal(4);
        IntPtr pf = Marshal.AllocHGlobal(4);
        IntPtr pp = Marshal.AllocHGlobal(IntPtr.Size);
        try
        {
            RunTests.Assert(view.GetAdvise(IntPtr.Zero, IntPtr.Zero, IntPtr.Zero) == Native.S_OK,
                "GetAdvise tolerates all NULL out pointers");
            RunTests.Assert(view.SetAdvise(0, 0, IntPtr.Zero) == Native.S_OK, "SetAdvise NULL sink clears");

            var sink = new Sink();
            IntPtr unk = Marshal.GetIUnknownForObject(sink);
            try
            {
                RunTests.Assert(view.SetAdvise(2, 0, unk) == Native.DV_E_ASPECT, "SetAdvise rejects non-content aspect");
                RunTests.Assert(view.SetAdvise(0, 0, unk) == Native.DV_E_ASPECT, "SetAdvise rejects aspect 0 with sink");
                RunTests.Assert(view.SetAdvise(Native.DVASPECT_CONTENT, Native.ADVF_NODATA, IntPtr.Zero) == Native.E_INVALIDARG,
                    "SetAdvise rejects ADVF_NODATA on clear");
                RunTests.Assert(view.SetAdvise(Native.DVASPECT_CONTENT, Native.ADVF_NODATA, unk) == Native.E_INVALIDARG,
                    "SetAdvise rejects ADVF_NODATA with sink");

                RunTests.Assert(view.SetAdvise(Native.DVASPECT_CONTENT, 0, unk) == Native.S_OK, "SetAdvise content sink");
                Marshal.WriteIntPtr(pp, new IntPtr(1));
                RunTests.Assert(view.GetAdvise(pa, pf, pp) == Native.S_OK &&
                    Marshal.ReadInt32(pa) == Native.DVASPECT_CONTENT && Marshal.ReadInt32(pf) == 0 &&
                    Marshal.ReadIntPtr(pp) != IntPtr.Zero, "GetAdvise returns registered view advice");
                IntPtr registered = Marshal.ReadIntPtr(pp);
                if (registered != IntPtr.Zero) Marshal.Release(registered);

                // Each out pointer is individually optional.
                Marshal.WriteInt32(pa, 0);
                RunTests.Assert(view.GetAdvise(pa, IntPtr.Zero, IntPtr.Zero) == Native.S_OK &&
                    Marshal.ReadInt32(pa) == Native.DVASPECT_CONTENT, "GetAdvise tolerates NULL advf/sink pointers");
                Marshal.WriteInt32(pf, -1);
                RunTests.Assert(view.GetAdvise(IntPtr.Zero, pf, IntPtr.Zero) == Native.S_OK &&
                    Marshal.ReadInt32(pf) == 0, "GetAdvise tolerates NULL aspect/sink pointers");
                Marshal.WriteIntPtr(pp, IntPtr.Zero);
                RunTests.Assert(view.GetAdvise(IntPtr.Zero, IntPtr.Zero, pp) == Native.S_OK &&
                    Marshal.ReadIntPtr(pp) != IntPtr.Zero, "GetAdvise tolerates NULL aspect/advf pointers");
                registered = Marshal.ReadIntPtr(pp);
                if (registered != IntPtr.Zero) Marshal.Release(registered);
            }
            finally { Marshal.Release(unk); }

            // PRIMEFIRST|ONLYONCE notifies once and clears the connection.
            var prime = new Sink();
            IntPtr primeUnk = Marshal.GetIUnknownForObject(prime);
            RunTests.Assert(view.SetAdvise(Native.DVASPECT_CONTENT,
                Native.ADVF_PRIMEFIRST | Native.ADVF_ONLYONCE, primeUnk) == Native.S_OK,
                "SetAdvise PRIMEFIRST|ONLYONCE");
            Marshal.Release(primeUnk);
            RunTests.Assert(prime.ViewChanges == 1, "PRIMEFIRST delivered one OnViewChange");
            Marshal.WriteIntPtr(pp, new IntPtr(1));
            RunTests.Assert(view.GetAdvise(pa, pf, pp) == Native.S_OK && Marshal.ReadIntPtr(pp) == IntPtr.Zero,
                "ONLYONCE clears view connection after notification");

            RunTests.Assert(view.SetAdvise(Native.DVASPECT_CONTENT, 0, IntPtr.Zero) == Native.S_OK,
                "SetAdvise NULL sink clears existing connection");
            Marshal.WriteIntPtr(pp, new IntPtr(1));
            RunTests.Assert(view.GetAdvise(pa, pf, pp) == Native.S_OK && Marshal.ReadIntPtr(pp) == IntPtr.Zero,
                "GetAdvise reports no sink after clear");

            Native.SIZE extent;
            RunTests.Assert(view.GetExtent(2, -1, IntPtr.Zero, out extent) == Native.DV_E_ASPECT,
                "IViewObject2.GetExtent rejects non-content aspect");
            RunTests.Assert(view.GetExtent(Native.DVASPECT_CONTENT, -1, IntPtr.Zero, out extent) == Native.S_OK &&
                extent.cx == obj.Extent.cx && extent.cy == obj.Extent.cy,
                "IViewObject2.GetExtent returns current extent");

            IntPtr colorSet;
            RunTests.Assert(view.GetColorSet(Native.DVASPECT_CONTENT, -1, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero, out colorSet)
                == Native.E_NOTIMPL && colorSet == IntPtr.Zero, "IViewObject2.GetColorSet not implemented");
            uint token;
            RunTests.Assert(view.Freeze(Native.DVASPECT_CONTENT, -1, IntPtr.Zero, out token) == Native.E_NOTIMPL && token == 0,
                "IViewObject2.Freeze not implemented");
            RunTests.Assert(view.SetAdvise(Native.DVASPECT_CONTENT, Native.ADVF_DATAONSTOP, IntPtr.Zero) == Native.E_INVALIDARG,
                "SetAdvise rejects ADVF_DATAONSTOP");
            RunTests.Assert(view.Unfreeze(0) == Native.OLE_E_NOCONNECTION,
                "IViewObject2.Unfreeze reports OLE_E_NOCONNECTION when not frozen");
        }
        finally
        {
            Marshal.FreeHGlobal(pa);
            Marshal.FreeHGlobal(pf);
            Marshal.FreeHGlobal(pp);
        }
        Console.WriteLine("  OK IViewObject2 boundaries");
    }
}
