using System;
using System.Runtime.InteropServices;

namespace DrawioOleServer
{
    [ComVisible(true), ClassInterface(ClassInterfaceType.None),
     Guid("9C4A6E10-3B7D-4F25-8A91-2E6D5B8C0F13")]
    public class DrawioOleObject
    {
        internal delegate IntPtr WndProcDelegate(IntPtr hWnd, uint msg, IntPtr wParam, IntPtr lParam);

        public DrawioOleObject() { Program.AddActiveObject(1); }
        ~DrawioOleObject() { Program.AddActiveObject(-1); }
    }
}
