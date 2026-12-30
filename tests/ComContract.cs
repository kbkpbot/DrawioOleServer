using System;
using System.Runtime.InteropServices;
using DrawioOleServer;

static class ComContract
{
    public static int Run()
    {
        Guid clsid = new Guid("9C4A6E10-3B7D-4F25-8A91-2E6D5B8C0F13");
        Guid iunk = new Guid("00000000-0000-0000-C000-000000000046");
        object obj;
        Native.CoCreateInstance(ref clsid, IntPtr.Zero, Native.CLSCTX_LOCAL_SERVER, ref iunk, out obj);
        RunTests.Assert(obj != null, "CoCreateInstance returned null");
        Marshal.ReleaseComObject(obj);
        Console.WriteLine("  OK IUnknown");

        Guid icf = typeof(IClassFactory).GUID;
        object cf;
        Native.CoGetClassObject(ref clsid, Native.CLSCTX_LOCAL_SERVER, IntPtr.Zero, ref icf, out cf);
        RunTests.Assert(cf is IClassFactory, "CoGetClassObject did not return IClassFactory");
        Marshal.ReleaseComObject(cf);
        Console.WriteLine("  OK IClassFactory");
        return 0;
    }
}
