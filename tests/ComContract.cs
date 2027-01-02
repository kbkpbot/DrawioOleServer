using System;
using System.Runtime.InteropServices;
using DrawioOleServer;

static class NativeExtra
{
    [DllImport("gdi32.dll")] public static extern uint GetMetaFileBitsEx(IntPtr hmf, uint cbBuffer, byte[] data);
    [DllImport("gdi32.dll")] public static extern bool DeleteMetaFile(IntPtr hmf);
}

static class ComContract
{
    public static int Run()
    {
        // Native layout guards: PAINTSTRUCT is 72 bytes (x64) with BYTE rgbReserved[32];
        // a missing SizeConst makes it 48 bytes and lets BeginPaint overflow the buffer.
        RunTests.Assert(Marshal.SizeOf(typeof(Native.PAINTSTRUCT)) == 72,
            "PAINTSTRUCT managed size must match native 72 bytes");
        RunTests.Assert(Marshal.SizeOf(typeof(Native.FORMATETC)) == 32,
            "FORMATETC managed size must match native 32 bytes");
        Guid clsid = new Guid("9C4A6E10-3B7D-4F25-8A91-2E6D5B8C0F13");
        Guid[] iids = {
            new Guid("00000000-0000-0000-C000-000000000046"), // IUnknown
            new Guid("00000112-0000-0000-C000-000000000046"), // IOleObject
            new Guid("0000010A-0000-0000-C000-000000000046"), // IPersistStorage
            new Guid("0000010B-0000-0000-C000-000000000046"), // IPersistFile
            new Guid("00000127-0000-0000-C000-000000000046"), // IViewObject2
            new Guid("0000010E-0000-0000-C000-000000000046"), // IDataObject
            new Guid("00000113-0000-0000-C000-000000000046"), // IOleInPlaceObject
        };
        foreach (var id in iids)
        {
            Guid iid = id;
            object o;
            Native.CoCreateInstance(ref clsid, IntPtr.Zero, Native.CLSCTX_LOCAL_SERVER, ref iid, out o);
            Marshal.ReleaseComObject(o);
            Console.WriteLine("  OK " + iid);
        }

        // OleCreate via IStorage (requires InprocHandler32=ole32.dll)
        string path = System.IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "contract.bin");
        IStorage stg;
        Native.StgCreateDocfile(path, 0x1000 | 0x2 | 0x10, 0, out stg);
        Native.WriteClassStg(stg, ref clsid);
        Guid persist = typeof(IPersistStorage).GUID;
        object oleObj;
        Native.OleCreate(ref clsid, ref persist, 0, IntPtr.Zero, IntPtr.Zero, stg, out oleObj);
        RunTests.Assert(oleObj != null, "OleCreate");
        Guid iDataObject = typeof(IDataObject).GUID;
        object dobjRaw;
        Native.CoCreateInstance(ref clsid, IntPtr.Zero, Native.CLSCTX_LOCAL_SERVER, ref iDataObject, out dobjRaw);
        IDataObject dobj = (IDataObject)dobjRaw;
        Marshal.ReleaseComObject(stg);
        Console.WriteLine("  OK OleCreate");

        // oleidl.h: IOleObject::GetClipboardData returns IDataObject**, not IUnknown**.
        Guid iidOle = typeof(IOleObject).GUID;
        object oleRaw;
        Native.CoCreateInstance(ref clsid, IntPtr.Zero, Native.CLSCTX_LOCAL_SERVER, ref iidOle, out oleRaw);
        IDataObject clipObj;
        RunTests.Assert(((IOleObject)oleRaw).GetClipboardData(0, out clipObj) == Native.S_OK && clipObj != null,
            "IOleObject.GetClipboardData returns IDataObject");
        Native.FORMATETC clipFmt = new Native.FORMATETC {
            cfFormat = Native.CF_UNICODETEXT, dwAspect = Native.DVASPECT_CONTENT,
            lindex = -1, tymed = Native.TYMED_HGLOBAL
        };
        RunTests.Assert(clipObj.QueryGetData(ref clipFmt) == Native.S_OK,
            "GetClipboardData IDataObject vtable works out-of-proc");
        Marshal.ReleaseComObject(clipObj);
        Marshal.ReleaseComObject(oleRaw);
        Console.WriteLine("  OK GetClipboardData");

        // Verify IDataObject CF_ENHMETAFILE returns a playable EMF
        Native.FORMATETC fe = new Native.FORMATETC { cfFormat = Native.CF_ENHMETAFILE, dwAspect = Native.DVASPECT_CONTENT, tymed = Native.TYMED_ENHMF };
        Native.STGMEDIUM med;
        int hr = dobj.GetData(ref fe, out med);
        RunTests.Assert(hr == Native.S_OK, "IDataObject.GetData(CF_ENHMETAFILE) hr=0x" + hr.ToString("X8"));
        RunTests.Assert(med.tymed == Native.TYMED_ENHMF && med.union != IntPtr.Zero, "STGMEDIUM ENHMF");
        uint size = Native.GetEnhMetaFileBits(med.union, 0, null);
        RunTests.Assert(size > 1000, "EMF size from COM = " + size);
        Native.DeleteEnhMetaFile(med.union);
        Console.WriteLine("  OK CF_ENHMETAFILE " + size + " bytes");

        Native.FORMATETC mf = new Native.FORMATETC { cfFormat = Native.CF_METAFILEPICT, dwAspect = Native.DVASPECT_CONTENT, tymed = Native.TYMED_MFPICT };
        RunTests.Assert(dobj.QueryGetData(ref mf) == Native.S_OK, "QueryGetData CF_METAFILEPICT");
        Native.STGMEDIUM medMf;
        int hrMf = dobj.GetData(ref mf, out medMf);
        RunTests.Assert(hrMf == Native.S_OK, "GetData CF_METAFILEPICT hr=0x" + hrMf.ToString("X8"));
        RunTests.Assert(medMf.tymed == Native.TYMED_MFPICT && medMf.union != IntPtr.Zero, "STGMEDIUM MFPICT");
        IntPtr mp = Native.GlobalLock(medMf.union);
        Native.METAFILEPICT pict = (Native.METAFILEPICT)Marshal.PtrToStructure(mp, typeof(Native.METAFILEPICT));
        Native.GlobalUnlock(medMf.union);
        RunTests.Assert(pict.hMF != IntPtr.Zero, "METAFILEPICT.hMF");
        uint wmfSize = NativeExtra.GetMetaFileBitsEx(pict.hMF, 0, null);
        RunTests.Assert(wmfSize > 100, "WMF size=" + wmfSize);
        NativeExtra.DeleteMetaFile(pict.hMF);
        Native.GlobalFree(medMf.union);
        Console.WriteLine("  OK CF_METAFILEPICT WMF " + wmfSize + " bytes");

        // Boundary: QueryGetData rejects invalid aspect / unknown format / wrong tymed.
        Native.FORMATETC badAspect = new Native.FORMATETC {
            cfFormat = Native.CF_ENHMETAFILE, dwAspect = 2, lindex = -1, tymed = Native.TYMED_ENHMF
        };
        RunTests.Assert(dobj.QueryGetData(ref badAspect) == Native.DV_E_ASPECT, "QueryGetData rejects non-content aspect");
        Native.FORMATETC unknown = new Native.FORMATETC {
            cfFormat = 9999, dwAspect = Native.DVASPECT_CONTENT, lindex = -1, tymed = Native.TYMED_HGLOBAL
        };
        RunTests.Assert(dobj.QueryGetData(ref unknown) == Native.DV_E_FORMATETC, "QueryGetData rejects unknown format");
        Native.FORMATETC wrongTymed = new Native.FORMATETC {
            cfFormat = Native.CF_ENHMETAFILE, dwAspect = Native.DVASPECT_CONTENT, lindex = -1, tymed = Native.TYMED_HGLOBAL
        };
        RunTests.Assert(dobj.QueryGetData(ref wrongTymed) == Native.DV_E_TYMED, "QueryGetData rejects wrong tymed");
        Native.FORMATETC zeroTymed = new Native.FORMATETC {
            cfFormat = Native.CF_METAFILEPICT, dwAspect = Native.DVASPECT_CONTENT, lindex = -1, tymed = 0
        };
        RunTests.Assert(dobj.QueryGetData(ref zeroTymed) == Native.DV_E_TYMED, "QueryGetData rejects zero tymed");
        Native.FORMATETC unionTymed = new Native.FORMATETC {
            cfFormat = Native.CF_METAFILEPICT, dwAspect = Native.DVASPECT_CONTENT, lindex = -1,
            tymed = Native.TYMED_MFPICT | Native.TYMED_ENHMF
        };
        RunTests.Assert(dobj.QueryGetData(ref unionTymed) == Native.S_OK, "QueryGetData accepts tymed bitmask");

        // GetData error paths and Unicode text payload.
        Native.STGMEDIUM badMed;
        RunTests.Assert(dobj.GetData(ref badAspect, out badMed) == Native.DV_E_ASPECT, "GetData rejects non-content aspect");
        RunTests.Assert(dobj.GetData(ref unknown, out badMed) == Native.DV_E_FORMATETC, "GetData rejects unknown format");
        RunTests.Assert(dobj.GetData(ref wrongTymed, out badMed) == Native.DV_E_TYMED, "GetData rejects wrong tymed");
        Native.FORMATETC textFmt = new Native.FORMATETC {
            cfFormat = Native.CF_UNICODETEXT, dwAspect = Native.DVASPECT_CONTENT, lindex = -1, tymed = Native.TYMED_HGLOBAL
        };
        Native.STGMEDIUM textMed;
        RunTests.Assert(dobj.GetData(ref textFmt, out textMed) == Native.S_OK &&
            textMed.tymed == Native.TYMED_HGLOBAL && textMed.union != IntPtr.Zero,
            "GetData CF_UNICODETEXT returns HGLOBAL");
        IntPtr textPtr = Native.GlobalLock(textMed.union);
        string textValue = Marshal.PtrToStringUni(textPtr);
        Native.GlobalUnlock(textMed.union);
        Native.ReleaseStgMedium(ref textMed);
        RunTests.Assert(!string.IsNullOrEmpty(textValue) && textValue.Contains("Hello draw.io OLE"),
            "CF_UNICODETEXT contains diagram XML");
        Native.STGMEDIUM zeroMed = new Native.STGMEDIUM();
        int zeroHereHr = dobj.GetDataHere(ref mf, ref zeroMed);
        RunTests.Assert(zeroHereHr == Native.DV_E_TYMED,
            "GetDataHere with TYMED_NULL medium rejected by COM marshaller (hr=0x" + zeroHereHr.ToString("X8") + ")");
        Native.STGMEDIUM hglobalMed = new Native.STGMEDIUM {
            tymed = Native.TYMED_HGLOBAL,
            union = Native.GlobalAlloc(0x0002, new UIntPtr(16))
        };
        // The proxy validates that the medium tymed matches the FORMATETC before the call
        // reaches the server; an ENHMF format with an HGLOBAL medium is rejected there.
        int gdhHr = dobj.GetDataHere(ref mf, ref hglobalMed);
        RunTests.Assert(gdhHr == Native.DV_E_TYMED,
            "GetDataHere ENHMF FORMATETC with HGLOBAL medium rejected (hr=0x" + gdhHr.ToString("X8") + ")");
        // With a consistent (cf, tymed) pair the call reaches the server, which rejects
        // the unsupported GetDataHere transfer itself.
        int gdhTextHr = dobj.GetDataHere(ref textFmt, ref hglobalMed);
        RunTests.Assert(gdhTextHr == Native.DV_E_FORMATETC,
            "GetDataHere on server rejects unsupported transfer (hr=0x" + gdhTextHr.ToString("X8") + ")");
        int setDataHr = dobj.SetData(ref textFmt, ref hglobalMed, 0);
        RunTests.Assert(setDataHr == Native.E_NOTIMPL,
            "SetData reports not implemented (hr=0x" + setDataHr.ToString("X8") + ")");
        Native.GlobalFree(hglobalMed.union);

        // GetCanonicalFormatEtc must return DATA_S_SAMEFORMATETC with ptd cleared.
        Native.FORMATETC canonIn = new Native.FORMATETC {
            cfFormat = Native.CF_ENHMETAFILE, ptd = IntPtr.Zero,
            dwAspect = Native.DVASPECT_CONTENT, lindex = -1, tymed = Native.TYMED_ENHMF
        };
        Native.FORMATETC canonOut;
        RunTests.Assert(dobj.GetCanonicalFormatEtc(ref canonIn, out canonOut) == Native.DATA_S_SAMEFORMATETC,
            "GetCanonicalFormatEtc returns DATA_S_SAMEFORMATETC");
        RunTests.Assert(canonOut.ptd == IntPtr.Zero && canonOut.cfFormat == canonIn.cfFormat &&
            canonOut.dwAspect == canonIn.dwAspect && canonOut.lindex == canonIn.lindex &&
            canonOut.tymed == canonIn.tymed, "GetCanonicalFormatEtc copies fields with ptd=NULL");

        IEnumFORMATETC enumBad;
        RunTests.Assert(dobj.EnumFormatEtc(2, out enumBad) == Native.E_NOTIMPL, "EnumFormatEtc rejects DATADIR_SET");

        // IViewObject2 boundary behavior on the out-of-proc server.
        Guid iidView = new Guid("00000127-0000-0000-C000-000000000046");
        object viewRaw;
        Native.CoCreateInstance(ref clsid, IntPtr.Zero, Native.CLSCTX_LOCAL_SERVER, ref iidView, out viewRaw);
        IViewObject2 view = (IViewObject2)viewRaw;
        RunTests.Assert(view.Draw(2, -1, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero,
            IntPtr.Zero, IntPtr.Zero, IntPtr.Zero, UIntPtr.Zero) == Native.DV_E_ASPECT,
            "IViewObject2.Draw rejects non-content aspect");
        RunTests.Assert(view.Draw(Native.DVASPECT_CONTENT, -1, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero,
            IntPtr.Zero, IntPtr.Zero, IntPtr.Zero, UIntPtr.Zero) == Native.E_INVALIDARG,
            "IViewObject2.Draw rejects NULL bounds/DC with E_INVALIDARG (windowed object)");
        Native.SIZE viewSize;
        RunTests.Assert(view.GetExtent(2, -1, IntPtr.Zero, out viewSize) == Native.DV_E_ASPECT,
            "IViewObject2.GetExtent rejects non-content aspect");
        RunTests.Assert(view.GetExtent(Native.DVASPECT_CONTENT, -1, IntPtr.Zero, out viewSize) == Native.S_OK &&
            viewSize.cx > 0 && viewSize.cy > 0, "IViewObject2.GetExtent returns positive extent");
        IntPtr colorSet;
        RunTests.Assert(view.GetColorSet(Native.DVASPECT_CONTENT, -1, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero,
            out colorSet) == Native.E_NOTIMPL, "IViewObject2.GetColorSet not implemented");
        uint freezeToken;
        RunTests.Assert(view.Freeze(Native.DVASPECT_CONTENT, -1, IntPtr.Zero, out freezeToken) == Native.E_NOTIMPL,
            "IViewObject2.Freeze not implemented");
        RunTests.Assert(view.Unfreeze(0) == Native.OLE_E_NOCONNECTION,
            "IViewObject2.Unfreeze reports no frozen drawing");
        IntPtr vA = Marshal.AllocHGlobal(4), vF = Marshal.AllocHGlobal(4), vS = Marshal.AllocHGlobal(IntPtr.Size);
        RunTests.Assert(view.SetAdvise(0, 0, IntPtr.Zero) == Native.S_OK, "IViewObject2.SetAdvise NULL clears");
        // Across processes the RPC proxy/stub layer answers NULL [out] pointers with
        // RPC_X_NULL_REF_POINTER (0x800706F4); server-side NULL tolerance is covered
        // in-process by ComBoundaryTests.
        int nullAdviseHr = view.GetAdvise(IntPtr.Zero, IntPtr.Zero, IntPtr.Zero);
        RunTests.Assert(nullAdviseHr == unchecked((int)0x800706F4),
            "IViewObject2.GetAdvise NULL out pointers rejected by proxy (hr=0x" + nullAdviseHr.ToString("X8") + ")");
        RunTests.Assert(view.GetAdvise(vA, vF, vS) == Native.S_OK && Marshal.ReadIntPtr(vS) == IntPtr.Zero,
            "IViewObject2.GetAdvise reports no connection after clear");
        Marshal.FreeHGlobal(vA); Marshal.FreeHGlobal(vF); Marshal.FreeHGlobal(vS);
        Marshal.ReleaseComObject(viewRaw);
        Console.WriteLine("  OK COM boundary contract");

        IEnumFORMATETC en;
        dobj.EnumFormatEtc(1, out en);
        IntPtr arr = Marshal.AllocHGlobal(8 * Marshal.SizeOf(typeof(Native.FORMATETC)));
        IntPtr fetchedPtr = Marshal.AllocHGlobal(4);
        en.Next(8, arr, fetchedPtr);
        uint fetched = (uint)Marshal.ReadInt32(fetchedPtr);
        Marshal.FreeHGlobal(fetchedPtr);
        bool hasMf = false, hasEmf = false;
        int sz = Marshal.SizeOf(typeof(Native.FORMATETC));
        for (uint i = 0; i < fetched; i++)
        {
            Native.FORMATETC item = (Native.FORMATETC)Marshal.PtrToStructure(new IntPtr(arr.ToInt64() + i * sz), typeof(Native.FORMATETC));
            if (item.cfFormat == Native.CF_METAFILEPICT) hasMf = true;
            if (item.cfFormat == Native.CF_ENHMETAFILE) hasEmf = true;
        }
        Marshal.FreeHGlobal(arr);
        Marshal.ReleaseComObject(en);
        RunTests.Assert(hasMf && hasEmf, "EnumFormatEtc exposes both metafile formats");
        Marshal.ReleaseComObject(dobj);
        Console.WriteLine("  OK EnumFormatEtc");

        // Regression: multi-sink Advise, cookie semantics, aspect validation, Clone index, offline guard
        var local = new DrawioOleObject();
        var s1 = new TestSink();
        var s2 = new TestSink();
        uint c1, c2;
        RunTests.Assert(local.Advise(s1, out c1) == Native.S_OK, "Advise sink 1");
        RunTests.Assert(local.Advise(s2, out c2) == Native.S_OK, "Advise sink 2");
        RunTests.Assert(c1 != c2, "Advise returns distinct cookies");
        RunTests.Assert(local.Unadvise(c1) == Native.S_OK, "Unadvise valid cookie");
        RunTests.Assert(local.Unadvise(c1) != Native.S_OK, "Unadvise unknown cookie fails");
        IntPtr enumAdvise;
        RunTests.Assert(local.EnumAdvise(out enumAdvise) == Native.OLE_E_ADVISENOTSUPPORTED,
            "EnumAdvise reports unsupported");
        RunTests.Assert(((IDataObject)local).EnumDAdvise(out enumAdvise) == Native.OLE_E_ADVISENOTSUPPORTED,
            "EnumDAdvise reports unsupported");
        Native.FORMATETC nodata = new Native.FORMATETC {
            cfFormat = Native.CF_METAFILEPICT, dwAspect = Native.DVASPECT_CONTENT,
            lindex = -1, tymed = Native.TYMED_MFPICT
        };
        uint nodataCookie;
        RunTests.Assert(((IDataObject)local).DAdvise(ref nodata, Native.ADVF_NODATA, IntPtr.Zero, out nodataCookie) == Native.E_INVALIDARG,
            "DAdvise rejects null sink");
        RunTests.Assert(local.SetAdvise(Native.DVASPECT_CONTENT, Native.ADVF_NODATA, IntPtr.Zero) == Native.E_INVALIDARG,
            "SetAdvise rejects ADVF_NODATA");
        RunTests.Assert(local.Draw(2 /*DVASPECT_THUMBNAIL*/, 0, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero,
            IntPtr.Zero, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero, UIntPtr.Zero) == Native.DV_E_ASPECT, "Draw rejects invalid aspect");
        var enFmt = new EnumFormatEtcImpl();
        IntPtr buf = Marshal.AllocHGlobal(2 * Marshal.SizeOf(typeof(Native.FORMATETC)));
        IntPtr cnt = Marshal.AllocHGlobal(4);
        RunTests.Assert(enFmt.Next(2, buf, cnt) == Native.S_OK && Marshal.ReadInt32(cnt) == 2, "EnumFormatEtc Next");
        IEnumFORMATETC fmtClone;
        enFmt.Clone(out fmtClone);
        RunTests.Assert(fmtClone.Next(1, buf, cnt) == Native.S_OK && Marshal.ReadInt32(cnt) == 1,
            "EnumFormatEtc.Clone preserves index");
        // objidl.h: pceltFetched may be NULL when celt == 1.
        RunTests.Assert(enFmt.Reset() == Native.S_OK && enFmt.Next(1, buf, IntPtr.Zero) == Native.S_OK,
            "EnumFormatEtc Next(celt=1) tolerates NULL pceltFetched");
        Marshal.FreeHGlobal(buf);
        var enVerb = new EnumOleVerbImpl();
        IntPtr vbuf = Marshal.AllocHGlobal(2 * Marshal.SizeOf(typeof(Native.OLEVERB)));
        RunTests.Assert(enVerb.Skip(1) == Native.S_OK, "EnumOleVerb Skip");
        IEnumOLEVERB verbClone;
        enVerb.Clone(out verbClone);
        RunTests.Assert(verbClone.Next(2, vbuf, cnt) == Native.S_FALSE && Marshal.ReadInt32(cnt) == 1,
            "EnumOleVerb.Clone preserves index");
        RunTests.Assert(enVerb.Next(1, vbuf, IntPtr.Zero) == Native.S_OK,
            "EnumOleVerb Next(celt=1) tolerates NULL pceltFetched");
        Marshal.FreeHGlobal(vbuf);
        Marshal.FreeHGlobal(cnt);
        // ADVF_NODATA data advise delivers TYMED_NULL; ADVF_PRIMEFIRST | ONLYONCE
        // fires one OnDataChange and removes the connection.
        var advSink = new TestSink();
        IntPtr advUnknown = Marshal.GetIUnknownForObject(advSink);
        uint advCookie;
        RunTests.Assert(((IDataObject)local).DAdvise(ref nodata,
            Native.ADVF_NODATA | Native.ADVF_PRIMEFIRST | Native.ADVF_ONLYONCE,
            advUnknown, out advCookie) == Native.S_OK, "DAdvise accepts ADVF_NODATA");
        Marshal.Release(advUnknown);
        RunTests.Assert(advSink.DataChanges == 1 && advSink.NullMedium,
            "ADVF_PRIMEFIRST|ONLYONCE delivered one TYMED_NULL OnDataChange");
        RunTests.Assert(((IDataObject)local).DUnadvise(advCookie) != Native.S_OK,
            "ADVF_ONLYONCE removed connection");

        // Caller-owned FORMATETC.ptd is only valid during DAdvise: OnDataChange must not
        // echo it back (RPC would marshal a freed DVTARGETDEVICE* -> heap corruption).
        var ptdSink = new TestSink();
        IntPtr ptdUnknown = Marshal.GetIUnknownForObject(ptdSink);
        Native.FORMATETC withPtd = nodata;
        withPtd.ptd = new IntPtr(0x1234);
        uint ptdCookie;
        RunTests.Assert(((IDataObject)local).DAdvise(ref withPtd,
            Native.ADVF_NODATA | Native.ADVF_PRIMEFIRST | Native.ADVF_ONLYONCE,
            ptdUnknown, out ptdCookie) == Native.S_OK, "DAdvise accepts FORMATETC with ptd");
        Marshal.Release(ptdUnknown);
        RunTests.Assert(ptdSink.DataChanges == 1 && ptdSink.LastPtd == IntPtr.Zero,
            "DAdvise drops caller-owned ptd before OnDataChange");

        // View advise with ADVF_PRIMEFIRST|ONLYONCE delivers one OnViewChange then clears.
        var viewSink = new TestSink();
        IntPtr viewUnknown = Marshal.GetIUnknownForObject(viewSink);
        RunTests.Assert(local.SetAdvise(Native.DVASPECT_CONTENT,
            Native.ADVF_PRIMEFIRST | Native.ADVF_ONLYONCE, viewUnknown) == Native.S_OK,
            "SetAdvise accepts PRIMEFIRST|ONLYONCE");
        Marshal.Release(viewUnknown);
        RunTests.Assert(viewSink.ViewChanges == 1, "ADVF_PRIMEFIRST delivered one OnViewChange");
        IntPtr pa = Marshal.AllocHGlobal(4), pf = Marshal.AllocHGlobal(4), pp = Marshal.AllocHGlobal(IntPtr.Size);
        Marshal.WriteIntPtr(pp, new IntPtr(1));
        RunTests.Assert(local.GetAdvise(pa, pf, pp) == Native.S_OK && Marshal.ReadIntPtr(pp) == IntPtr.Zero,
            "ADVF_ONLYONCE cleared view advise");
        // oleidl.h: every IViewObject::GetAdvise out pointer is optional (caller may pass NULL).
        RunTests.Assert(local.GetAdvise(IntPtr.Zero, IntPtr.Zero, IntPtr.Zero) == Native.S_OK,
            "GetAdvise tolerates NULL out pointers");
        Marshal.FreeHGlobal(pa); Marshal.FreeHGlobal(pf); Marshal.FreeHGlobal(pp);

        RunTests.Assert(OfflineWebView.IsAllowed("http://drawio.ole.local/index.html"), "Local virtual host allowed");
        RunTests.Assert(!OfflineWebView.IsAllowed("https://fonts.googleapis.com/css?family=Helvetica"), "External font blocked");
        RunTests.Assert(!OfflineWebView.IsAllowed("https://cdn1.iconfinder.com/x.png"), "External image blocked");
        Console.WriteLine("  OK COM contract regressions");
        return 0;
    }

    sealed class TestSink : IAdviseSink
    {
        public int DataChanges;
        public int ViewChanges;
        public bool NullMedium;
        public IntPtr LastPtd;
        public int OnDataChange(ref Native.FORMATETC pFormatetc, ref Native.STGMEDIUM pStgMedium)
        {
            DataChanges++;
            NullMedium = pStgMedium.tymed == 0;
            LastPtd = pFormatetc.ptd;
            return 0;
        }
        public int OnViewChange(uint dwAspect, int lindex) { ViewChanges++; return 0; }
        public int OnRename(IntPtr pmk) { return 0; }
        public int OnSave() { return 0; }
        public int OnClose() { return 0; }
    }
}
