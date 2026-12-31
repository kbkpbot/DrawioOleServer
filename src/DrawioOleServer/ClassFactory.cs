using System;
using System.Runtime.InteropServices;

namespace DrawioOleServer
{
    [ComVisible(true), ClassInterface(ClassInterfaceType.None),
     Guid("7F3B9D21-6C48-4E1A-B250-8A4D1E6F0C33")]
    public class DrawioClassFactory : IClassFactory
    {
        public int CreateInstance(object pUnkOuter, ref Guid riid, out IntPtr ppvObject)
        {
            ppvObject = IntPtr.Zero;
            if (pUnkOuter != null) return Native.CLASS_E_NOAGGREGATION;
            Program.NoteActivity();
            try
            {
                DrawioOleObject obj = new DrawioOleObject();
                IntPtr unk = Marshal.GetIUnknownForObject(obj);
                int hr = Marshal.QueryInterface(unk, ref riid, out ppvObject);
                Marshal.Release(unk);
                return hr;
            }
            catch (Exception ex)
            {
                Program.LogWrite("CreateInstance failed: " + ex);
                return Native.E_FAIL;
            }
        }

        public int LockServer(int fLock)
        {
            Program.AddLock(fLock != 0);
            return Native.S_OK;
        }
    }
}
