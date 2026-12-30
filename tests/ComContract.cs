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
        return 0;
    }
}
