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

        IEnumFORMATETC en;
        dobj.EnumFormatEtc(1, out en);
        IntPtr arr = Marshal.AllocHGlobal(8 * Marshal.SizeOf(typeof(Native.FORMATETC)));
        uint fetched;
        en.Next(8, arr, out fetched);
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
            IntPtr.Zero, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero, 0) == Native.DV_E_ASPECT, "Draw rejects invalid aspect");
        var enFmt = new EnumFormatEtcImpl();
        IntPtr buf = Marshal.AllocHGlobal(2 * Marshal.SizeOf(typeof(Native.FORMATETC)));
        uint got;
        RunTests.Assert(enFmt.Next(2, buf, out got) == Native.S_OK && got == 2, "EnumFormatEtc Next");
        IEnumFORMATETC fmtClone;
        enFmt.Clone(out fmtClone);
        RunTests.Assert(fmtClone.Next(1, buf, out got) == Native.S_OK && got == 1, "EnumFormatEtc.Clone preserves index");
        Marshal.FreeHGlobal(buf);
        var enVerb = new EnumOleVerbImpl();
        IntPtr vbuf = Marshal.AllocHGlobal(2 * Marshal.SizeOf(typeof(Native.OLEVERB)));
        RunTests.Assert(enVerb.Skip(1) == Native.S_OK, "EnumOleVerb Skip");
        IEnumOLEVERB verbClone;
        enVerb.Clone(out verbClone);
        RunTests.Assert(verbClone.Next(2, vbuf, out got) == Native.S_FALSE && got == 1, "EnumOleVerb.Clone preserves index");
        Marshal.FreeHGlobal(vbuf);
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

        // View advise with ADVF_PRIMEFIRST|ONLYONCE delivers one OnViewChange then clears.
        var viewSink = new TestSink();
        IntPtr viewUnknown = Marshal.GetIUnknownForObject(viewSink);
        RunTests.Assert(local.SetAdvise(Native.DVASPECT_CONTENT,
            Native.ADVF_PRIMEFIRST | Native.ADVF_ONLYONCE, viewUnknown) == Native.S_OK,
            "SetAdvise accepts PRIMEFIRST|ONLYONCE");
        Marshal.Release(viewUnknown);
        RunTests.Assert(viewSink.ViewChanges == 1, "ADVF_PRIMEFIRST delivered one OnViewChange");
        uint va, vf; IntPtr vp;
        RunTests.Assert(local.GetAdvise(out va, out vf, out vp) == Native.S_OK && vp == IntPtr.Zero,
            "ADVF_ONLYONCE cleared view advise");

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
        public int OnDataChange(ref Native.FORMATETC pFormatetc, ref Native.STGMEDIUM pStgMedium)
        {
            DataChanges++;
            NullMedium = pStgMedium.tymed == 0;
            return 0;
        }
        public int OnViewChange(uint dwAspect, int lindex) { ViewChanges++; return 0; }
        public int OnRename(IntPtr pmk) { return 0; }
        public int OnSave() { return 0; }
        public int OnClose() { return 0; }
    }
}
