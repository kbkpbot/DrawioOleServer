using System;

namespace DrawioOleServer
{
    sealed class EditorWindow
    {
        public static int ActiveWindowCount { get { return 0; } }
        public static void Open(DrawioOleObject owner) { Program.LogWrite("EditorWindow stub Open"); }
        public static void CloseIfOwner(DrawioOleObject owner) { }
        public static IntPtr GetHwnd(DrawioOleObject owner) { return IntPtr.Zero; }
    }
}
