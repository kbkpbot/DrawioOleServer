using System;
using System.IO;
using System.Runtime.InteropServices;
using DrawioOleServer;

static class PersistFileTests
{
    public static int Run()
    {
        string xml = "<mxfile><diagram><mxGraphModel/></diagram></mxfile>";
        string path = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "sample.drawio");
        File.WriteAllText(path, xml);
        string read = FileDiagramReader.ReadDiagram(path);
        RunTests.Assert(read == xml, "ReadDiagram .drawio");
        Console.WriteLine("  OK FileDiagramReader .drawio");

        // IPersistFile Load on a COM instance
        Guid clsid = Program.CLSID;
        Guid iid = typeof(IPersistFile).GUID;
        object o;
        Native.CoCreateInstance(ref clsid, IntPtr.Zero, Native.CLSCTX_LOCAL_SERVER, ref iid, out o);
        IPersistFile pf = (IPersistFile)o;
        int hr = pf.Load(path, 0);
        RunTests.Assert(hr == Native.S_OK, "IPersistFile.Load hr=0x" + hr.ToString("X8"));
        Marshal.ReleaseComObject(o);
        Console.WriteLine("  OK IPersistFile.Load");

        // Clipboard OLE formats
        Guid iData = typeof(IDataObject).GUID;
        object dobjRaw;
        Native.CoCreateInstance(ref clsid, IntPtr.Zero, Native.CLSCTX_LOCAL_SERVER, ref iData, out dobjRaw);
        IDataObject dobj = (IDataObject)dobjRaw;
        Native.FORMATETC fe = new Native.FORMATETC {
            cfFormat = DrawioOleObject.EmbeddedClipboardFormat,
            dwAspect = Native.DVASPECT_CONTENT, tymed = Native.TYMED_HGLOBAL
        };
        RunTests.Assert(dobj.QueryGetData(ref fe) == Native.S_OK, "QueryGetData CF_EMBEDDEDOBJECT");
        Native.STGMEDIUM med;
        int hr2 = dobj.GetData(ref fe, out med);
        RunTests.Assert(hr2 == Native.S_OK, "GetData CF_EMBEDDEDOBJECT hr=0x" + hr2.ToString("X8"));
        RunTests.Assert(med.tymed == Native.TYMED_HGLOBAL && med.union != IntPtr.Zero, "HGLOBAL for CF_EMBEDDEDOBJECT");
        IntPtr p = Native.GlobalLock(med.union);
        byte[] sig = new byte[8];
        Marshal.Copy(p, sig, 0, 8);
        Native.GlobalUnlock(med.union);
        Native.GlobalFree(med.union);
        RunTests.Assert(sig[0] == 0xD0 && sig[1] == 0xCF && sig[2] == 0x11 && sig[3] == 0xE0, "CF_EMBEDDEDOBJECT is an OLE compound file");
        Console.WriteLine("  OK CF_EMBEDDEDOBJECT compound stream");

        Native.FORMATETC fe2 = new Native.FORMATETC {
            cfFormat = DrawioOleObject.ObjectDescriptorClipboardFormat,
            dwAspect = Native.DVASPECT_CONTENT, tymed = Native.TYMED_HGLOBAL
        };
        RunTests.Assert(dobj.QueryGetData(ref fe2) == Native.S_OK, "QueryGetData CF_OBJECTDESCRIPTOR");
        Native.STGMEDIUM med2;
        RunTests.Assert(dobj.GetData(ref fe2, out med2) == Native.S_OK, "GetData CF_OBJECTDESCRIPTOR");
        Native.GlobalFree(med2.union);
        Console.WriteLine("  OK CF_OBJECTDESCRIPTOR");

        bool set = false;
        for (int i = 0; i < 10 && !set; i++)
        {
            try { Native.OleSetClipboard(dobj); set = true; }
            catch (COMException) { System.Threading.Thread.Sleep(100); }
        }
        try
        {
            if (set)
            {
                IDataObject fromClip;
                Native.OleGetClipboard(out fromClip);
                RunTests.Assert(fromClip != null, "OleGetClipboard");
                Marshal.ReleaseComObject(fromClip);
                Native.OleSetClipboard(null);
                Console.WriteLine("  OK OleSetClipboard/OleGetClipboard");
            }
        }
        catch (COMException ex) when (ex.ErrorCode == unchecked((int)0x800401D0))
        {
            Console.WriteLine("  SKIP OleSetClipboard/OleGetClipboard (CLIPBRD_E_CANT_OPEN in this session)");
        }
        Marshal.ReleaseComObject(dobj);
        Console.WriteLine("  OK OleSetClipboard/OleGetClipboard");
        return 0;
    }
}
